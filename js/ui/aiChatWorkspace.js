/**
 * aiChatWorkspace.js - Antarmuka Percakapan AI Asisten Profesional (Gaya ChatGPT + Eksekusi Dokumen)
 * Menyediakan dua mode UI yang berbagi riwayat & memori percakapan secara real-time:
 * 1. renderAiChatWorkspace() -> Tab layar penuh "AI Asisten" (Sidebar Riwayat + Thread Chat + Saran Cepat)
 * 2. mountCompactChatDrawer() -> Drawer sidebar di dalam Word Pro & Lembar Kerja
 */

import { store } from '../state.js';
import { showToast } from './notification.js';
import { callAiChatTurn, convertAiBlocksToDocumentBlocks, runAiDocumentOcr } from '../ai/client.js';
import { extractDocumentForAiAnalysis } from '../ai/documentOcr.js';
import { extractLocalFolderFiles, loadVaultFolderAttachments } from '../ai/folderAnalyzer.js';
import { fetchGeneralDocFileCloud } from '../sync/workspaceClient.js';
import {
  SCHOOL_UNITS,
  adaptDocumentModelForUnit,
  detectTargetUnitFromText,
  resolveSchoolProfileForUnit,
  resolveDocumentSchoolProfile
} from '../letters/schoolProfile.js';
import {
  CHAT_FOLDERS,
  CHAT_QUICK_TEMPLATES,
  CHAT_HINT_EXAMPLES,
  computeChatMemoryStats,
  filterChatSessions,
  formatChatTimestamp,
  formatTimeOnly
} from '../ai/chatEngine.js';
import {
  shouldAllowLayoutRestructure,
  buildSurgicalIndexFromSmartPages,
  applySurgicalPatchesToSmartPages,
  buildSurgicalIndexFromDocModel,
  applySurgicalPatchesToDocModel
} from '../ai/surgicalEdit.js';
import { aiJsonToSmartDocModel, docModelToSmartPages } from './smartWordCanvas.js';
import { extractClipboardImageFiles } from '../letters/imageMedia.js';
import { uiIcon } from './icons.js';
import { getPersistedPanelPrefs, saveCopilotPinned } from './workspaceShellHelper.js';
import {
  loadAiWorkspaceUiPrefs,
  saveAiWorkspaceUiPrefs,
  renderRichMarkdownHtml,
  AIWS_RIGHT_QUICK_ACTIONS
} from './aiChatWorkspaceUi.js';

const chatImageThumbMap = new Map();
function rememberChatThumb(attId, dataUrl) {
  if (!attId || !dataUrl) return;
  chatImageThumbMap.set(attId, dataUrl);
  if (chatImageThumbMap.size > 30) {
    const oldestKey = chatImageThumbMap.keys().next().value;
    chatImageThumbMap.delete(oldestKey);
  }
}

function esc(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getUserInitials() {
  const u = store.getState().authUser;
  const src = String(u?.displayName || u?.username || 'AD').trim();
  const words = src.split(/\s+/).filter(Boolean);
  if (words.length >= 2) {
    return `${words[0][0]}${words[1][0]}`.toUpperCase();
  }
  return src.slice(0, 2).toUpperCase() || 'AD';
}

function formatRichInlineText(raw = '') {
  const escaped = esc(raw);
  return escaped
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\r?\n/g, '<br>');
}

async function readFileAsAttachment(file) {
  const extracted = await extractDocumentForAiAnalysis(file);
  if (extracted?.previewDataUrl) {
    rememberChatThumb(extracted.id, extracted.previewDataUrl);
  }
  return extracted;
}

function buildActiveSnapshotFromStore(targetWorkspace = 'smart-canvas') {
  const state = store.getState();
  const school = state.schoolProfile;
  const letterOptions = store.getLetterOptions();

  if (targetWorkspace === 'none') {
    return { snapshot: null, hasContent: false };
  }

  if (targetWorkspace === 'canvas') {
    const doc = state.document;
    const hasContent = Boolean(
      doc && !doc.isBlankDraft && (doc.blocks || []).some(
        b => b && (b.type === 'table' || b.type === 'identityTable' || b.type === 'list' || (b.type === 'paragraph' && String(b.text || b.runs?.map(r => r.text).join('') || '').trim()))
      )
    );
    if (!hasContent) return { snapshot: null, hasContent: false };
    const idx = buildSurgicalIndexFromDocModel(doc, { letterOptions });
    return { snapshot: idx.snapshot, hasContent: true };
  }

  const smart = state.smartDocument;
  const pages = Array.isArray(smart?.pages) ? smart.pages : [];
  const hasSmartContent = pages.some((p) => {
    const plain = String(p?.html || '').replace(/<[^>]+>/g, '').trim();
    return plain.length > 10 || /<table/i.test(p?.html || '');
  });
  if (!hasSmartContent) {
    // Fallback cek apakah dokumen Lembar Kerja punya isi jika Word Pro belum diisi
    const doc = state.document;
    const hasDocContent = Boolean(
      doc && !doc.isBlankDraft && (doc.blocks || []).some(
        b => b && (b.type === 'table' || b.type === 'identityTable' || (b.type === 'paragraph' && String(b.text || b.runs?.map(r => r.text).join('') || '').trim()))
      )
    );
    if (!hasDocContent) return { snapshot: null, hasContent: false };
    const converted = docModelToSmartPages(doc, school);
    const idx = buildSurgicalIndexFromSmartPages(converted.pages, school, { letterOptions });
    return { snapshot: idx.snapshot, hasContent: true, fallbackPages: converted.pages };
  }
  const idx = buildSurgicalIndexFromSmartPages(pages, school, { letterOptions });
  return { snapshot: idx.snapshot, hasContent: true };
}

function computeDryRunChangesForMessage(action, preferredWorkspace = 'smart-canvas') {
  if (!action) return [];
  const state = store.getState();
  const school = state.schoolProfile;
  const opts = store.getLetterOptions();
  const editPlan = action.editPlan;

  if (action.type === 'create_letter' && action.letterDraft) {
    const d = action.letterDraft;
    const items = [];
    if (d.letterTitle || d.title) items.push({ targetLabel: 'Judul Surat', before: '(dokumen baru)', after: d.letterTitle || d.title });
    if (d.kodeJenisSurat || d.nomorSurat) items.push({ targetLabel: 'Kode / Nomor', before: '-', after: `${d.kodeJenisSurat || 'DINAS'} · ${d.nomorSurat || 'Otomatis'}` });
    if (d.hal || d.perihal) items.push({ targetLabel: 'Perihal', before: '-', after: d.hal || d.perihal });
    if (d.tujuan) items.push({ targetLabel: 'Tujuan', before: '-', after: d.tujuan });
    if (Array.isArray(d.blocks)) {
      items.push({ targetLabel: 'Struktur Blok', before: '-', after: `${d.blocks.length} blok isi (paragraf / tabel / daftar)` });
    }
    if (d.pageSetup) {
      const ps = d.pageSetup;
      items.push({
        targetLabel: 'Format Halaman',
        before: '-',
        after: `${String(ps.paperSize || 'a4').toUpperCase()} · ${ps.fontFamily || 'Times New Roman'} ${ps.fontSize || 12}pt`
      });
    }
    return items;
  }

  if (action.type === 'edit_letter' && editPlan) {
    if (Array.isArray(action.changes) && action.changes.length > 0) {
      return action.changes;
    }
    const target = action.targetWorkspace || preferredWorkspace || 'smart-canvas';
    if (target === 'canvas' && state.document) {
      const dry = applySurgicalPatchesToDocModel(state.document, editPlan, {
        allowLayoutRestructure: shouldAllowLayoutRestructure(action.userInstruction || ''),
        letterOptions: opts
      });
      return dry.changes || [];
    }
    const pages = Array.isArray(state.smartDocument?.pages) && state.smartDocument.pages.length > 0
      ? state.smartDocument.pages
      : docModelToSmartPages(state.document || { blocks: [] }, school).pages;
    const dry = applySurgicalPatchesToSmartPages(pages, editPlan, {
      schoolProfile: school,
      allowLayoutRestructure: shouldAllowLayoutRestructure(action.userInstruction || ''),
      letterOptions: opts
    });
    return dry.changes || [];
  }

  return [];
}

function applyActionToStoreWorkspace(action, explicitWorkspace = '') {
  const state = store.getState();
  const baseSchool = state.schoolProfile;
  const detectedUnit = action.targetUnitId
    || detectTargetUnitFromText(action.userInstruction || '', null)
    || detectTargetUnitFromText(`${action.letterDraft?.letterTitle || ''} ${action.letterDraft?.nomorSurat || ''} ${action.letterDraft?.signer?.name || ''}`, null)
    || baseSchool?.unitId
    || 'smk';
  const school = action.schoolProfile || resolveSchoolProfileForUnit(detectedUnit, baseSchool, state.kopGallery || []);
  const prevOpts = store.getLetterOptions();
  const targetWs = explicitWorkspace || action.targetWorkspace || 'smart-canvas';

  if (action.type === 'create_letter' && action.letterDraft) {
    const docModel = aiJsonToSmartDocModel(action.letterDraft, school, prevOpts);
    docModel.targetUnitId = school.unitId;
    const prevDocBackup = state.document ? JSON.parse(JSON.stringify(state.document)) : null;
    const prevSmartBackup = state.smartDocument ? JSON.parse(JSON.stringify(state.smartDocument)) : null;

    if (docModel.extractedPageSetup || docModel.pageSetup) {
      store.updateLetterOptions(docModel.extractedPageSetup || docModel.pageSetup);
    }

    if (targetWs === 'canvas') {
      store.clearActiveUploadedDocx();
      store.setActiveVaultId(null, 'standard');
      store.setState({ document: docModel, docxViewMode: 'canvas' }, true);
    } else {
      const converted = docModelToSmartPages(docModel, school);
      const nextSmart = {
        pages: converted.pages,
        meta: converted.meta,
        targetUnitId: school.unitId,
        schoolProfile: school
      };
      store.setState({ smartDocument: nextSmart }, false);
      store.setActiveVaultId(null, 'smart');
    }

    return {
      targetWorkspace: targetWs,
      appliedCount: 1,
      changes: computeDryRunChangesForMessage(action, targetWs),
      undoBackup: {
        workspace: targetWs,
        prevDocument: prevDocBackup,
        prevSmartDocument: prevSmartBackup,
        prevOpts
      }
    };
  }

  if (action.type === 'edit_letter' && action.editPlan) {
    const allowLayoutRestructure = shouldAllowLayoutRestructure(action.userInstruction || '');
    const explicitSwitchUnit = detectTargetUnitFromText(action.userInstruction || '', null);
    if (targetWs === 'canvas') {
      const baseDoc = state.document ? JSON.parse(JSON.stringify(state.document)) : null;
      const docSchool = explicitSwitchUnit
        ? school
        : resolveDocumentSchoolProfile(state.document, school, state.kopGallery || []);
      const patchResult = applySurgicalPatchesToDocModel(state.document, action.editPlan, {
        allowLayoutRestructure,
        letterOptions: prevOpts
      });
      if (patchResult.mode === 'restructure_needed' && Array.isArray(action.editPlan.blocks)) {
        const rebuilt = aiJsonToSmartDocModel(action.editPlan, docSchool, prevOpts);
        rebuilt.targetUnitId = docSchool.unitId;
        store.clearActiveUploadedDocx();
        store.setState({ document: rebuilt, docxViewMode: 'canvas' }, true);
        return {
          targetWorkspace: 'canvas',
          appliedCount: 1,
          changes: [{ targetLabel: 'Dokumen Lengkap', before: 'Struktur lama', after: action.editPlan.summaryOfChanges || 'Diperbarui' }],
          undoBackup: { workspace: 'canvas', prevDocument: baseDoc, prevOpts }
        };
      }
      if (patchResult.pageSetupUpdates) {
        store.updateLetterOptions(patchResult.pageSetupUpdates);
      }
      let patchedDoc = {
        ...patchResult.docModel,
        targetUnitId: docSchool.unitId,
        letterData: {
          ...(patchResult.docModel?.letterData || {}),
          schoolProfile: docSchool
        },
        ...(state.document?.verification ? { verification: state.document.verification } : {}),
        ...(state.document?.qrPlacement ? { qrPlacement: state.document.qrPlacement } : {})
      };
      if (explicitSwitchUnit) {
        patchedDoc = adaptDocumentModelForUnit(patchedDoc, explicitSwitchUnit, {
          activeSchoolProfile: baseSchool,
          kopGallery: state.kopGallery || []
        });
      }
      if (patchResult.appliedCount === 0 && !patchResult.pageSetupUpdates) {
        return {
          targetWorkspace: 'canvas',
          appliedCount: 0,
          changes: [],
          warnings: patchResult.warnings || [],
          undoBackup: null
        };
      }
      store.clearActiveUploadedDocx();
      store.setState({ document: patchedDoc, docxViewMode: 'canvas' }, true);
      return {
        targetWorkspace: 'canvas',
        appliedCount: patchResult.appliedCount ?? 0,
        changes: patchResult.changes || [],
        warnings: patchResult.warnings || [],
        undoBackup: { workspace: 'canvas', prevDocument: baseDoc, prevOpts }
      };
    }

    // Target Word Pro (smart-canvas)
    const prevSmartBackup = state.smartDocument ? JSON.parse(JSON.stringify(state.smartDocument)) : null;
    const effectiveSmartSchool = explicitSwitchUnit
      ? school
      : resolveDocumentSchoolProfile(state.smartDocument, school, state.kopGallery || []);
    let livePages = Array.isArray(state.smartDocument?.pages) ? state.smartDocument.pages : [];
    if (livePages.length === 0 && state.document) {
      livePages = docModelToSmartPages(state.document, effectiveSmartSchool).pages;
    }
    const patchResult = applySurgicalPatchesToSmartPages(livePages, action.editPlan, {
      schoolProfile: effectiveSmartSchool,
      allowLayoutRestructure,
      letterOptions: prevOpts,
      renderBlocksToPageHtml: (aiBlocks = []) => {
        const miniDoc = { blocks: convertAiBlocksToDocumentBlocks(aiBlocks) };
        return docModelToSmartPages(miniDoc, effectiveSmartSchool).pages.map(mp => mp.html).filter(Boolean).join('\n');
      }
    });

    let nextSmart;
    if (patchResult.mode === 'restructure_needed' && Array.isArray(action.editPlan.blocks)) {
      const rebuilt = aiJsonToSmartDocModel(action.editPlan, effectiveSmartSchool, prevOpts);
      rebuilt.targetUnitId = effectiveSmartSchool.unitId;
      const converted = docModelToSmartPages(rebuilt, effectiveSmartSchool);
      nextSmart = {
        pages: converted.pages,
        meta: converted.meta,
        targetUnitId: effectiveSmartSchool.unitId,
        schoolProfile: effectiveSmartSchool,
        ...(state.smartDocument?.verification ? { verification: state.smartDocument.verification } : {}),
        ...(state.smartDocument?.qrPlacement ? { qrPlacement: state.smartDocument.qrPlacement } : {})
      };
    } else {
      if (patchResult.pageSetupUpdates) {
        store.updateLetterOptions(patchResult.pageSetupUpdates);
      }
      const patchedPages = explicitSwitchUnit && effectiveSmartSchool?.kopImage
        ? (patchResult.pages || []).map((p, idx) => {
            if (idx !== 0 || typeof p?.html !== 'string') return p;
            const nextHtml = p.html.replace(
              /(<img\b[^>]*class=["'][^"']*sheet-kop-image[^"']*["'][^>]*\bsrc=["'])([^"']+)(["'])/i,
              `$1${effectiveSmartSchool.kopImage}$3`
            );
            return nextHtml === p.html ? p : { ...p, html: nextHtml };
          })
        : patchResult.pages;
      nextSmart = {
        ...(state.smartDocument || {}),
        pages: patchedPages,
        meta: patchResult.meta || state.smartDocument?.meta,
        targetUnitId: effectiveSmartSchool.unitId,
        schoolProfile: effectiveSmartSchool,
        ...(state.smartDocument?.verification ? { verification: state.smartDocument.verification } : {}),
        ...(state.smartDocument?.qrPlacement ? { qrPlacement: state.smartDocument.qrPlacement } : {})
      };
    }

    if (patchResult.mode !== 'restructure_needed' && patchResult.appliedCount === 0 && !patchResult.pageSetupUpdates) {
      return {
        targetWorkspace: 'smart-canvas',
        appliedCount: 0,
        changes: [],
        warnings: patchResult.warnings || [],
        undoBackup: null
      };
    }

    store.setState({ smartDocument: nextSmart }, false);
    return {
      targetWorkspace: 'smart-canvas',
      appliedCount: patchResult.mode === 'restructure_needed' ? 1 : (patchResult.appliedCount ?? 0),
      changes: patchResult.changes || [],
      warnings: patchResult.warnings || [],
      undoBackup: { workspace: 'smart-canvas', prevSmartDocument: prevSmartBackup, prevOpts }
    };
  }

  return null;
}

const SVG_CHAT_BOT = `<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="8" width="18" height="12" rx="4"/><path d="M12 2v6"/><circle cx="12" cy="2" r="1.3" fill="currentColor"/><circle cx="8.5" cy="14" r="1.4" fill="currentColor"/><circle cx="15.5" cy="14" r="1.4" fill="currentColor"/></svg>`;
const SVG_PLUS = `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>`;
const SVG_PIN = `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 17v5"/><path d="M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V7a1 1 0 0 1 1-1 2 2 0 0 0 0-4H8a2 2 0 0 0 0 4 1 1 0 0 1 1 1z"/></svg>`;
const SVG_CLIP = `<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m21.44 11.05-9.19 9.19a6 6 0 0 1-8.49-8.49l8.57-8.57A4 4 0 1 1 18 8.84l-8.59 8.57a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>`;
const SVG_SEND = `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/></svg>`;
const SVG_CHECK = `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>`;
const SVG_EYE = `<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>`;

function renderQuickTplIcon(iconKey) {
  if (iconKey === 'calendar') {
    return `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>`;
  }
  if (iconKey === 'briefcase') {
    return `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 7V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v2"/></svg>`;
  }
  if (iconKey === 'users') {
    return `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>`;
  }
  return `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg>`;
}

const SVG_HISTORY = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15.5 14"/></svg>`;
const SVG_SPLIT = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="16" rx="2"/><line x1="9" y1="4" x2="9" y2="20"/></svg>`;
const SVG_EXPAND = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="15 3 21 3 21 9"/><polyline points="9 21 3 21 3 15"/><line x1="21" y1="3" x2="14" y2="10"/><line x1="3" y1="21" x2="10" y2="14"/></svg>`;
const SVG_COMPRESS = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="4 14 10 14 10 20"/><polyline points="20 10 14 10 14 4"/><line x1="14" y1="10" x2="21" y2="3"/><line x1="3" y1="21" x2="10" y2="14"/></svg>`;
const SVG_ZAP = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/></svg>`;
const SVG_ARCHIVE_KB = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"/><path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"/></svg>`;
const SVG_SPARKLE = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m12 3 1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/></svg>`;
const SVG_BOOK = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"/><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"/></svg>`;
const SVG_CALENDAR = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>`;

const sharedUndoMap = new Map(); // msgId -> undoBackup (berbagi lintas remount drawer Word)
const drawerWideStateMap = new Map(); // editorKey -> boolean (pertahankan Mode Fokus saat re-render kanvas)
const drawerModeTabMap = new Map(); // editorKey -> 'create' | 'edit' | 'analyze' | 'template'
const drawerContextMap = new Map(); // editorKey -> 'whole' | 'page' | 'selection' | 'attached' | 'template' | 'school'
const drawerReviewBeforeMap = new Map(); // editorKey -> boolean (default false agar sidebar editor langsung terapkan)
const connectedControllers = new Set();

const COPILOT_CONTEXT_LABELS = {
  whole: 'Seluruh Dokumen',
  page: 'Halaman Aktif',
  selection: 'Teks Terpilih',
  attached: 'Dokumen Terlampir',
  template: 'Template Aktif',
  school: 'Data Sekolah Aktif'
};

const COPILOT_DOC_CHIPS = [
  { id: 'ket', label: 'Surat Keterangan', icon: 'doc', prompt: 'Buatkan Surat Keterangan Siswa Aktif resmi lengkap dengan kop, nomor surat, data identitas siswa, dan blok tanda tangan Kepala Sekolah.' },
  { id: 'und', label: 'Surat Undangan', icon: 'mail', prompt: 'Buatkan Surat Undangan Rapat resmi sekolah lengkap dengan hari/tanggal, waktu, tempat, acara, dan blok tanda tangan.' },
  { id: 'st', label: 'Surat Tugas', icon: 'briefcase', prompt: 'Buatkan Surat Tugas resmi untuk guru/staf mengikuti kegiatan dinas lengkap dengan identitas petugas, jadwal, dan tanda tangan.' },
  { id: 'se', label: 'Surat Edaran', icon: 'fileText', prompt: 'Buatkan Surat Edaran resmi sekolah kepada orang tua/wali siswa mengenai pengumuman kegiatan dan jadwal.' },
  { id: 'sk', label: 'Surat Keputusan', icon: 'award', prompt: 'Buatkan Surat Keputusan (SK) Kepala Sekolah lengkap dengan Menimbang, Mengingat, Memutuskan, dan Diktum penetapan.' },
  { id: 'sppd', label: 'SPPD Resmi', icon: 'target', prompt: 'Buatkan paket Surat Tugas dan SPPD resmi 3 halaman sesuai format kedinasan sekolah.' },
  { id: 'prop', label: 'Proposal / LPJ', icon: 'filePlus', prompt: 'Buatkan dokumen panjang Proposal Kegiatan Sekolah / LPJ multi-halaman lengkap dengan BAB I Pendahuluan, Latar Belakang, Tujuan, Susunan Panitia, Jadwal Acara, Rincian Anggaran (RAB), dan Penutup.' },
  { id: 'sop', label: 'SOP / Panduan', icon: 'layers', prompt: 'Buatkan dokumen panjang Standar Operasional Prosedur (SOP) Sekolah lengkap dengan Tujuan, Ruang Lingkup, Definisi, Tabel Prosedur Langkah Kerja, dan Penanggung Jawab.' },
  { id: 'folderrep', label: 'Laporan Folder', icon: 'vault', prompt: 'Analisa seluruh isi file dan folder terlampir (atau folder Gudang Dokumen) secara mendalam lalu buatkan laporan analisis dokumen yang lengkap berisi inventaris berkas, bedah substansi tiap file, matriks temuan, dan rekomendasi tindak lanjut.' },
  { id: 'long100', label: 'Dokumen s.d. 100 Hal', icon: 'expandText', prompt: 'Buatkan dokumen lengkap sepanjang [15] halaman (bisa sampai 100 halaman) dengan struktur bab yang mendalam, tabel analisis, dan penomoran halaman otomatis mengenai [topik dokumen].' }
];

const COPILOT_EDIT_ACTIONS = [
  { id: 'puebi', label: 'Perbaiki Ejaan PUEBI', icon: 'spellcheck', prompt: 'Perbaiki seluruh ejaan, tanda baca, kapitalisasi, dan kalimat agar sesuai kaidah PUEBI resmi kedinasan tanpa mengubah substansi data.' },
  { id: 'para', label: 'Rapikan Paragraf', icon: 'alignJustify', prompt: 'Rapikan struktur paragraf, alur pembuka, isi, dan penutup agar ringkas, runtut, dan mudah dibaca.' },
  { id: 'polish', label: 'Rapikan Format', icon: 'wand', quickKey: 'polish', prompt: 'Rapikan format dokumen secara menyeluruh menjadi tata letak surat dinas sekolah yang rapi.' },
  { id: 'summary', label: 'Ringkas Isi', icon: 'summary', prompt: 'Ringkas isi surat ini agar lebih padat, jelas, dan langsung pada pokok informasi tanpa menghilangkan data penting.' },
  { id: 'expand', label: 'Perpanjang Isi', icon: 'expandText', prompt: 'Perjelas dan perpanjang uraian isi surat dengan bahasa dinas yang formal, sopan, dan terstruktur.' },
  { id: 'tone', label: 'Ubah Gaya Bahasa', icon: 'languages', prompt: 'Tingkatkan gaya bahasa dokumen ini menjadi sangat formal, santun, dan baku sesuai tata naskah dinas pendidikan.' },
  { id: 'table', label: 'Buat Tabel', icon: 'table', prompt: 'Tambahkan tabel terstruktur yang rapi untuk rincian jadwal/peserta pada bagian isi surat.' },
  { id: 'lampiran', label: 'Buat Lampiran', icon: 'filePlus', prompt: 'Tambahkan halaman Lampiran baru lengkap dengan judul lampiran, nomor surat rujukan, dan tabel daftar rincian.' },
  { id: 'kop', label: 'Buat Kop Surat', icon: 'institution', prompt: 'Pastikan bagian kepala/kop surat dan identitas instansi sekolah aktif terpasang rapi di halaman pertama.' },
  { id: 'ttd', label: 'Buat Blok TTD', icon: 'penTool', prompt: 'Tambahkan atau rapikan blok tanda tangan resmi Kepala Sekolah beserta tempat, tanggal, jabatan, nama, dan NIP/NUPTK.' },
  { id: 'today', label: 'Ubah Tanggal', icon: 'calendar', quickKey: 'today', prompt: `Perbarui tanggal surat menjadi tanggal hari ini (${new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })}).` },
  { id: 'recipient', label: 'Ubah Penerima', icon: 'userCheck', prompt: 'Rapikan dan perbarui bagian penerima surat (Kepada Yth.) agar sesuai standar surat resmi.' }
];

function refreshConnectedChatControllers() {
  const activeTab = typeof document !== 'undefined' ? (document.body?.dataset?.activeTab || '') : '';
  for (const ctrl of [...connectedControllers]) {
    if (!ctrl.isConnected()) {
      connectedControllers.delete(ctrl);
      continue;
    }
    if (ctrl.mode === 'full' && activeTab && activeTab !== 'ai-chat') {
      connectedControllers.delete(ctrl);
      continue;
    }
    ctrl.refresh();
  }
}

/**
 * Controller UI Percakapan bersama untuk Full Tab & Compact Drawer
 */
function initChatController(rootEl, config = {}) {
  const isFull = config.mode === 'full';
  for (const existing of [...connectedControllers]) {
    if (!existing.isConnected() || existing.rootEl === rootEl || (isFull && existing.mode === 'full')) {
      try { existing.destroy?.(); } catch {}
      connectedControllers.delete(existing);
    }
  }
  const drawerKey = config.editorKind || 'drawer';
  let currentFolder = CHAT_FOLDERS.ALL;
  let searchQuery = '';
  let mobileSidebarOpen = false;
  let drawerHistoryOpen = false;
  let drawerWideOpen = !isFull && Boolean(drawerWideStateMap.get(drawerKey));
  let activeModeTab = drawerModeTabMap.get(drawerKey) || 'create'; // 'create' | 'edit' | 'analyze' | 'template'
  let cpContextExpanded = false;
  let savedDrawerWidthPx = (() => {
    try {
      const v = Number(localStorage.getItem('docbuilder_copilot_width_px'));
      return v >= 300 && v <= 600 ? v : 370;
    } catch {
      return 370;
    }
  })();
  let activeContextScope = drawerContextMap.get(drawerKey) || 'whole'; // 'whole' | 'page' | 'selection' | 'attached' | 'template' | 'school'
  let pinnedSelectionText = '';
  let isPanelPinned = getPersistedPanelPrefs().copilotPinned;
  let reviewBeforeApply = isFull
    ? !store.getChatAutoApply()
    : (drawerReviewBeforeMap.has(drawerKey) ? Boolean(drawerReviewBeforeMap.get(drawerKey)) : false);
  let templatesCollapsed = false;
  let isGenerating = false;
  let activeAbortController = null;
  let pendingAttachments = [];
  let pendingFolderManifest = null;
  let generationProgress = null;
  let vaultFolderPickerOpen = false;
  let lastFailedPrompt = '';
  const expandedDiffIds = new Set();

  // State UI lokal khusus halaman penuh AI Asisten (terisolasi dari Word Pro drawer)
  let uiPrefs = isFull ? loadAiWorkspaceUiPrefs() : null;
  let settingsPopoverOpen = false;
  let templatePopoverOpen = false;
  let openContextMenuSessionId = '';
  let draftPromptText = '';
  let isUserNearBottom = true;
  let scrollBottomBtnEl = null;

  const updateFullUiPrefs = (patch = {}) => {
    if (!isFull) return;
    uiPrefs = saveAiWorkspaceUiPrefs({ ...uiPrefs, ...patch });
  };

  const syncVisualViewportInset = () => {
    if (!isFull || typeof window === 'undefined' || !rootEl?.style) return;
    const vv = window.visualViewport;
    if (!vv) {
      rootEl.style.setProperty('--aiws-vv-bottom', '0px');
      return;
    }
    const keyboardOverlap = Math.max(0, Math.round(window.innerHeight - (vv.height + vv.offsetTop)));
    rootEl.style.setProperty('--aiws-vv-bottom', `${keyboardOverlap}px`);
  };

  const handleGlobalDocClick = (e) => {
    if (!controllerHandle.isConnected()) {
      controllerHandle.destroy();
      return;
    }
    if (!isFull) return;
    let needsRender = false;
    if (openContextMenuSessionId && !e.target?.closest?.('.aiws-ctx-wrap')) {
      openContextMenuSessionId = '';
      needsRender = true;
    }
    if (settingsPopoverOpen && !e.target?.closest?.('.aiws-settings-host')) {
      settingsPopoverOpen = false;
      needsRender = true;
    }
    if (templatePopoverOpen && !e.target?.closest?.('.aiws-tpl-pop-host')) {
      templatePopoverOpen = false;
      needsRender = true;
    }
    if (needsRender) renderAll();
  };

  if (isFull && typeof document !== 'undefined') {
    document.addEventListener('click', handleGlobalDocClick);
  }
  if (isFull && typeof window !== 'undefined' && window.visualViewport) {
    window.visualViewport.addEventListener('resize', syncVisualViewportInset);
    window.visualViewport.addEventListener('scroll', syncVisualViewportInset);
    syncVisualViewportInset();
  }

  const controllerHandle = {
    mode: isFull ? 'full' : 'drawer',
    rootEl,
    isConnected: () => {
      if (!rootEl || !rootEl.isConnected) return false;
      if (isFull && typeof document !== 'undefined') {
        const activeTab = document.body?.dataset?.activeTab || '';
        if (activeTab && activeTab !== 'ai-chat') return false;
      }
      return true;
    },
    destroy: () => {
      if (typeof document !== 'undefined') {
        document.removeEventListener('click', handleGlobalDocClick);
      }
      if (typeof window !== 'undefined' && window.visualViewport) {
        window.visualViewport.removeEventListener('resize', syncVisualViewportInset);
        window.visualViewport.removeEventListener('scroll', syncVisualViewportInset);
      }
    },
    refresh: () => renderAll(),
    focusWithSelection: (selText = '') => {
      pinnedSelectionText = String(selText || '').trim();
      if (pinnedSelectionText) {
        activeContextScope = 'selection';
        drawerContextMap.set(drawerKey, 'selection');
      }
      activeModeTab = 'edit';
      drawerModeTabMap.set(drawerKey, 'edit');
      renderAll();
      const inp = rootEl.querySelector('[data-chat-input="1"]');
      if (inp) {
        inp.focus();
        inp.placeholder = 'Ketik perubahan untuk teks yang dipilih...';
      }
    },
    setModeTab: (modeKey) => {
      if (['create', 'edit', 'analyze', 'template'].includes(modeKey)) {
        activeModeTab = modeKey;
        drawerModeTabMap.set(drawerKey, modeKey);
        renderAll();
      }
    }
  };
  connectedControllers.add(controllerHandle);

  const getPreferredWorkspace = () => {
    if (!isFull) return config.editorKind || 'smart-canvas';
    if (config.editorKind) return config.editorKind;
    return store.getActiveChatSession()?.targetWorkspace || 'smart-canvas';
  };

  function renderDrawerMessagesHtml(session) {
    const msgs = Array.isArray(session?.messages) ? session.messages : [];
    const lastAssistantId = [...msgs].reverse().find(m => m.role === 'assistant')?.id || '';
    const parts = msgs.map((m) => {
      const timeTxt = formatTimeOnly(m.timestamp);
      if (m.role === 'user') {
        const attHtml = Array.isArray(m.attachments) && m.attachments.length > 0
          ? `<div class="aichat-msg-atts">${m.attachments.map(a => {
              const thumb = chatImageThumbMap.get(a.id);
              return thumb
                ? `<div class="aichat-att-thumb-pill"><img src="${esc(thumb)}" alt="${esc(a.name)}" /><span>${esc(a.name)}</span></div>`
                : `<span class="aichat-att-pill">${uiIcon('paperclip', 12)} ${esc(a.name)}</span>`;
            }).join('')}</div>`
          : '';
        return `
          <div class="cp-msg is-user">
            <div class="cp-msg-head">
              <span class="cp-msg-role">${uiIcon('user', 13)} Anda</span>
              <span>${esc(timeTxt)}</span>
            </div>
            ${attHtml}
            <div class="cp-msg-body">${formatRichInlineText(m.text)}</div>
          </div>
        `;
      }

      const checklistHtml = Array.isArray(m.checklist) && m.checklist.length > 0
        ? `<ul class="aichat-checklist">${m.checklist.map(item => `<li><span class="aichat-check-badge">${uiIcon('check', 12)}</span><span>${formatRichInlineText(item)}</span></li>`).join('')}</ul>`
        : '';

      const followHtml = m.followUpQuestion
        ? `<div class="aichat-followup">${formatRichInlineText(m.followUpQuestion)}</div>`
        : '';

      let reviewHtml = '';
      if (m.action && (m.action.type === 'create_letter' || m.action.type === 'edit_letter')) {
        const status = m.action.status || 'pending';
        const isCreate = m.action.type === 'create_letter';
        const items = computeDryRunChangesForMessage(m.action, session.targetWorkspace);
        const hasUndo = sharedUndoMap.has(m.id);
        const wsTarget = config.editorKind || (session.targetWorkspace === 'canvas' ? 'canvas' : 'smart-canvas');

        const diffRowsHtml = items.length === 0
          ? '<div class="cp-diff-item">Struktur draf &amp; format siap diterapkan ke dokumen aktif.</div>'
          : items.slice(0, 8).map(ch => `
              <div class="cp-diff-item">
                <span class="cp-diff-label">${esc(ch.targetLabel || 'Perubahan')}</span>
                <div>
                  ${ch.before && ch.before !== '-' ? `<span class="cp-diff-old">${esc(String(ch.before).slice(0, 85))}</span>` : ''}
                  <span class="cp-diff-new">${esc(String(ch.after || '').slice(0, 110))}</span>
                </div>
              </div>
            `).join('');

        let footerControls = '';
        let warningBoxHtml = '';
        if (status === 'applied') {
          footerControls = `
            <span class="cp-applied-badge">${uiIcon('check', 12)} Diterapkan</span>
            ${hasUndo ? `<button type="button" class="cp-btn-sec" data-msg-act="undo" data-msg-id="${esc(m.id)}" title="Kembalikan dokumen sebelum edit AI">${uiIcon('rotateCcw', 13)} Undo AI Edit</button>` : ''}
          `;
        } else if (status === 'no_changes') {
          const warnList = Array.isArray(m.action.warnings) && m.action.warnings.length > 0
            ? m.action.warnings.slice(0, 3).join('; ')
            : 'Target blok atau teks yang dikirim AI tidak cocok dengan isi dokumen saat ini.';
          warningBoxHtml = `<div class="cp-warning-note">Belum ada teks di kanvas yang berubah (${esc(warnList)}).</div>`;
          footerControls = `
            <span class="cp-nochanges-badge">Belum Ada Perubahan</span>
            <button type="button" class="cp-btn-apply" data-msg-act="retry-comprehensive" data-msg-id="${esc(m.id)}" title="Minta AI memindai seluruh halaman dan menerapkan ulang perubahan secara menyeluruh">
              ${uiIcon('refresh', 13)} <span>Edit Ulang Menyeluruh</span>
            </button>
          `;
        } else if (status === 'rejected') {
          footerControls = `
            <span class="cp-rejected-badge">${uiIcon('x', 12)} Ditolak</span>
            <button type="button" class="cp-btn-sec" data-msg-act="apply" data-msg-id="${esc(m.id)}" data-ws="${esc(wsTarget)}">Terapkan Ulang</button>
          `;
        } else {
          footerControls = `
            <button type="button" class="cp-btn-apply" data-msg-act="apply" data-msg-id="${esc(m.id)}" data-ws="${esc(wsTarget)}">
              ${uiIcon('check', 13)} <span>${isCreate ? 'Terapkan Perubahan AI' : 'Apply All'}</span>
            </button>
            <button type="button" class="cp-btn-sec cp-btn-reject" data-msg-act="reject" data-msg-id="${esc(m.id)}" title="Tolak usulan perubahan tanpa mengubah dokumen">
              ${uiIcon('x', 13)} <span>Reject</span>
            </button>
          `;
        }

        reviewHtml = `
          <div class="cp-review-box">
            <div class="cp-review-head">
              <span>${isCreate ? 'Pratinjau Dokumen AI' : 'Pratinjau Perubahan (Sebelum vs Sesudah)'}</span>
              <span>${items.length} item</span>
            </div>
            <div class="cp-review-diff-list">${diffRowsHtml}</div>
            ${warningBoxHtml}
            <div class="cp-review-actions">${footerControls}</div>
          </div>
        `;
      }

      let outlineHtml = '';
      if (m.letterOutline && typeof m.letterOutline === 'object') {
        const out = m.letterOutline;
        outlineHtml = `
          <div class="cp-review-box">
            <div class="cp-review-head">
              <span>Kerangka: ${esc(out.letterTitle || 'Surat Resmi')}</span>
            </div>
            <div class="cp-review-diff-list">
              ${out.tujuan ? `<div class="cp-diff-item"><strong>Tujuan:</strong> ${esc(out.tujuan)}</div>` : ''}
              ${Array.isArray(out.mainPoints) ? out.mainPoints.map(p => `<div class="cp-diff-item">• ${esc(p)}</div>`).join('') : ''}
            </div>
            <div class="cp-review-actions">
              <button type="button" class="cp-btn-apply" data-outline-draft="${esc(m.id)}">${uiIcon('sparkle', 13)} Susun Draf Lengkap</button>
            </div>
          </div>
        `;
      }

      const quickRepliesHtml = Array.isArray(m.quickReplies) && m.quickReplies.length > 0
        ? `<div class="aichat-quickreplies-row">${m.quickReplies.map(qr => `<button type="button" class="aichat-qr-chip" data-quick-reply="${esc(qr)}">${esc(qr)}</button>`).join('')}</div>`
        : '';

      const retryHtml = m.isError && lastFailedPrompt
        ? `<div style="margin-top:6px;"><button type="button" class="cp-btn-sec" data-chat-act="retry-last">${uiIcon('refresh', 13)} Coba Kirim Ulang</button></div>`
        : '';

      return `
        <div class="cp-msg is-assistant">
          <div class="cp-msg-head">
            <span class="cp-msg-role">${uiIcon('sparkle', 13)} ${esc(m.modelLabel || 'AI Copilot')}</span>
            <span class="cp-msg-tools">
              <span>${esc(timeTxt)}</span>
              <button type="button" class="cp-msg-tool-btn" data-msg-act="copy" data-msg-id="${esc(m.id)}" title="Salin respons">${uiIcon('copy', 12)}</button>
              ${m.id === lastAssistantId && !isGenerating ? `<button type="button" class="cp-msg-tool-btn" data-chat-act="regenerate" title="Buat ulang respons terakhir">${uiIcon('refresh', 12)}</button>` : ''}
            </span>
          </div>
          <div class="cp-msg-body">${formatRichInlineText(m.text)}</div>
          ${checklistHtml}
          ${outlineHtml}
          ${reviewHtml}
          ${followHtml}
          ${quickRepliesHtml}
          ${retryHtml}
        </div>
      `;
    });

    if (isGenerating) {
      const progLabel = generationProgress?.label || 'Menganalisis konteks dokumen dan menyusun respons...';
      const progPct = Number.isFinite(generationProgress?.percent) ? Math.max(4, Math.min(100, generationProgress.percent)) : 0;
      parts.push(`
        <div class="cp-msg is-assistant">
          <div class="cp-msg-head">
            <span class="cp-msg-role">${uiIcon('sparkle', 13)} AI Copilot</span>
            <button type="button" class="cp-msg-tool-btn" data-chat-act="abort" title="Hentikan generasi">${uiIcon('stopSquare', 12)} Hentikan</button>
          </div>
          <div class="cp-msg-body" style="color:#475569;" data-progress-label="1">${esc(progLabel)}</div>
          ${progPct > 0 ? `
            <div class="aichat-progress-wrap">
              <div class="aichat-progress-track"><div class="aichat-progress-fill" data-progress-fill="1" style="width:${progPct}%;"></div></div>
              <span class="aichat-progress-pct" data-progress-pct="1">${progPct}%</span>
            </div>
          ` : ''}
        </div>
      `);
    }

    return parts.join('');
  }

  function renderDrawerModeContent(session) {
    const msgs = Array.isArray(session?.messages) ? session.messages : [];
    const hasChat = msgs.length > 0 || isGenerating;
    const vaultItems = (store.getState().letterVault || []).slice(0, 8);

    if (activeModeTab === 'edit') {
      return `
        ${hasChat ? renderDrawerMessagesHtml(session) : `
          <div class="cp-empty-intro">
            <div class="cp-intro-head">
              <h4>Edit &amp; Rapikan Dokumen</h4>
              <p>Pilih tindakan langsung atau ketik instruksi revisi. Hasil akan ditampilkan dengan pratinjau perubahan sebelum diterapkan.</p>
            </div>
          </div>
        `}
        <div class="cp-quick-section-title">Tindakan Dokumen AI</div>
        <div class="cp-action-list-grid">
          ${COPILOT_EDIT_ACTIONS.map(act => `
            <button type="button" class="cp-action-row-btn"
              ${act.quickKey ? `data-quick-editor="${esc(act.quickKey)}"` : `data-run-prompt="${esc(act.prompt)}"`}
              title="${esc(act.prompt)}">
              ${uiIcon(act.icon, 14)}
              <span>${esc(act.label)}</span>
            </button>
          `).join('')}
        </div>
      `;
    }

    if (activeModeTab === 'analyze') {
      return `
        ${hasChat ? renderDrawerMessagesHtml(session) : `
          <div class="cp-empty-intro">
            <div class="cp-intro-head">
              <h4>Analisis &amp; Audit Dokumen</h4>
              <p>Periksa kelengkapan unsur surat dinas, konsistensi data, dan kaidah PUEBI tanpa mengubah isi dokumen.</p>
            </div>
          </div>
        `}
        <div class="cp-quick-section-title">Pemeriksaan &amp; OCR Dokumen</div>
        <div class="cp-action-list-grid">
          <button type="button" class="cp-action-row-btn" data-chat-act="run-ocr-smart" title="Pindai teks &amp; tabel dari lampiran gambar/PDF/Word/Excel dengan Vision OCR">
            ${uiIcon('scan', 14)} <span>Pindai OCR Lampiran</span>
          </button>
          <button type="button" class="cp-action-row-btn" data-run-prompt="Analisa seluruh berkas atau folder terlampir secara menyeluruh lalu buatkan laporan dokumen lengkap yang memuat inventaris berkas, bedah substansi, temuan utama, tabel perbandingan, dan rekomendasi tindak lanjut." title="Analisa isi seluruh folder/berkas lalu buat laporan lengkap">
            ${uiIcon('vault', 14)} <span>Analisa Folder → Laporan</span>
          </button>
          <button type="button" class="cp-action-row-btn" data-analyze-prompt="Lakukan analisis dokumen dan lampiran secara mendalam: identifikasi jenis dokumen, ringkasan eksekutif, angka/tanggal/nomor surat penting, kelengkapan unsur resmi, kejanggalan data, serta rekomendasi tindak lanjut.">
            ${uiIcon('fileSearch', 14)} <span>Analisis Mendalam</span>
          </button>
          <button type="button" class="cp-action-row-btn" data-analyze-prompt="Periksa ejaan PUEBI, tanda baca, dan penggunaan kata tidak baku dalam dokumen aktif. Daftar semua temuan beserta saran perbaikannya.">
            ${uiIcon('spellcheck', 14)} <span>Audit Ejaan PUEBI</span>
          </button>
          <button type="button" class="cp-action-row-btn" data-analyze-prompt="Buat ringkasan eksekutif poin-poin penting dari isi dokumen aktif atau lampiran beserta tindak lanjut yang disarankan.">
            ${uiIcon('summary', 14)} <span>Ringkas Eksekutif</span>
          </button>
          <button type="button" class="cp-action-row-btn" data-analyze-prompt="Evaluasi kejelasan dan kesopanan bahasa kedinasan dokumen aktif lalu berikan rekomendasi kalimat yang lebih resmi.">
            ${uiIcon('languages', 14)} <span>Evaluasi Bahasa</span>
          </button>
        </div>
      `;
    }

    if (activeModeTab === 'template') {
      return `
        <div class="cp-empty-intro">
          <div class="cp-intro-head">
            <h4>Template Surat Resmi</h4>
            <p>Pilih template surat standar atau gunakan arsip tersimpan dari Gudang Surat.</p>
          </div>
          <div class="cp-chip-grid">
            ${COPILOT_DOC_CHIPS.map(ch => `
              <button type="button" class="cp-doc-chip" data-tpl-prompt="${esc(ch.prompt)}" title="${esc(ch.label)}">
                ${uiIcon(ch.icon, 13)} <span>${esc(ch.label)}</span>
              </button>
            `).join('')}
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;margin-top:4px;">
            <span class="cp-quick-section-title" style="margin:0;">Arsip Gudang Surat (${vaultItems.length})</span>
            <button type="button" class="aichat-link-btn" data-chat-act="open-vault" style="font-size:11.5px;">Buka Gudang</button>
          </div>
          ${vaultItems.length > 0 ? `
            <div style="display:flex;flex-direction:column;gap:4px;">
              ${vaultItems.map(v => {
                const vLabel = v.title || v.name || 'Template';
                return `
                <button type="button" class="cp-action-row-btn" data-tpl-prompt="Buatkan surat baru dengan mengacu pada struktur dan gaya template Gudang Surat berjudul '${esc(vLabel)}'.">
                  ${uiIcon('doc', 14)} <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${esc(v.title || v.name || 'Dokumen Gudang')}</span>
                </button>
              `;
              }).join('')}
            </div>
          ` : '<div style="font-size:12px;color:#64748B;">Belum ada arsip di Gudang Surat.</div>'}
        </div>
      `;
    }

    // Default tab: 'create' (Buat Dokumen — persis gambar referensi!)
    return `
      ${hasChat ? renderDrawerMessagesHtml(session) : `
        <div class="cp-empty-intro">
          <div class="cp-intro-head">
            <h4>Buat Dokumen dengan AI</h4>
            <p>Tulis kebutuhan surat, AI akan menyusun draf lengkap dan rapi.</p>
          </div>
          <div class="cp-chip-grid">
            ${COPILOT_DOC_CHIPS.map(ch => `
              <button type="button" class="cp-doc-chip" data-tpl-prompt="${esc(ch.prompt)}" title="Isi prompt ${esc(ch.label)}">
                ${uiIcon(ch.icon, 13)} <span>${esc(ch.label)}</span>
              </button>
            `).join('')}
          </div>
          <div>
            <div class="cp-quick-section-title">Aksi Cepat</div>
            <div class="cp-quick-tiles">
              <button type="button" class="cp-quick-tile" data-quick-editor="puebi" title="Perbaiki ejaan PUEBI pada dokumen aktif">
                ${uiIcon('checkCircle', 17)}
                <span>Perbaiki Ejaan</span>
              </button>
              <button type="button" class="cp-quick-tile" data-quick-editor="polish" title="Rapikan format &amp; tata letak dokumen aktif">
                ${uiIcon('alignJustify', 17)}
                <span>Rapikan Format</span>
              </button>
              <button type="button" class="cp-quick-tile" data-run-prompt="Ringkas isi dokumen aktif agar lebih padat dan lugas tanpa menghilangkan data penting." title="Ringkas isi dokumen">
                ${uiIcon('summary', 17)}
                <span>Ringkas Isi</span>
              </button>
              <button type="button" class="cp-quick-tile" data-run-prompt="Ubah gaya bahasa dokumen aktif menjadi lebih resmi, santun, dan baku sesuai standar dinas pendidikan." title="Ubah gaya bahasa menjadi resmi">
                ${uiIcon('languages', 17)}
                <span>Ubah Gaya Bahasa</span>
              </button>
            </div>
          </div>
        </div>
      `}
    `;
  }

  function renderMessagesHtml(session) {
    const msgs = Array.isArray(session?.messages) ? session.messages : [];
    const initials = getUserInitials();
    const lastAssistantId = [...msgs].reverse().find(m => m.role === 'assistant' && !m.isError)?.id || '';

    if (msgs.length === 0 && !isGenerating) {
      const starterChips = CHAT_QUICK_TEMPLATES.slice(0, 4).map(t => `
        <button type="button" class="aiws-starter-chip" data-tpl-prompt="${esc(t.prompt)}">
          ${renderQuickTplIcon(t.icon)}
          <span>${esc(t.title)}</span>
        </button>
      `).join('');
      return `
        <div class="aiws-welcome">
          <div class="aiws-welcome-head">
            <span class="aiws-welcome-badge">${uiIcon('sparkle', 20)}</span>
            <div>
              <h3>AI Asisten Persuratan &amp; Dokumen Sekolah</h3>
              <p>Susun surat dinas resmi, periksa kaidah PUEBI, analisa berkas atau folder, dan buat laporan panjang langsung terhubung ke Word Pro.</p>
            </div>
          </div>
          <div class="aiws-starter-row">
            ${starterChips}
          </div>
          <div class="aiws-welcome-hints">
            <span>Konteks multi-turn aktif</span>
            <span>Mendukung PDF, Word, Excel, PPTX &amp; Gambar OCR</span>
            <span>Pratinjau &amp; konfirmasi sebelum mengubah Word Pro</span>
          </div>
        </div>
      `;
    }

    const parts = msgs.map((m) => {
      const timeTxt = formatTimeOnly(m.timestamp);
      if (m.role === 'user') {
        const attHtml = Array.isArray(m.attachments) && m.attachments.length > 0
          ? `<div class="aiws-msg-atts">${m.attachments.map(a => {
              const thumb = chatImageThumbMap.get(a.id);
              return thumb
                ? `<div class="aichat-att-thumb-pill"><img src="${esc(thumb)}" alt="${esc(a.name)}" /><span>${esc(a.name)}</span></div>`
                : `<span class="aichat-att-pill">${uiIcon('paperclip', 12)} ${esc(a.name)}</span>`;
            }).join('')}</div>`
          : '';
        return `
          <div class="aiws-msg-row is-user">
            <div class="aiws-bubble is-user">
              ${attHtml}
              <div class="aiws-user-text">${formatRichInlineText(m.text)}</div>
              <div class="aiws-user-meta">
                <span>${esc(timeTxt)}</span>
                <span class="aiws-user-check" aria-hidden="true">${uiIcon('check', 12)}</span>
              </div>
            </div>
            <div class="aiws-avatar is-user" title="Pengguna">${esc(initials)}</div>
          </div>
        `;
      }

      if (m.isError) {
        return `
          <div class="aiws-msg-row is-assistant">
            <div class="aiws-avatar is-bot" title="AI Asisten">${uiIcon('sparkle', 16)}</div>
            <div class="aiws-msg-body">
              <div class="aiws-error-card">
                <div class="aiws-error-head">${uiIcon('alertTriangle', 15)} <strong>Gagal Memproses Permintaan</strong></div>
                <p>${esc(m.text)}</p>
                ${m.followUpQuestion ? `<small>${esc(m.followUpQuestion)}</small>` : ''}
                ${lastFailedPrompt ? `<div class="aiws-error-actions"><button type="button" class="aiws-btn-sec" data-chat-act="retry-last">${uiIcon('refresh', 13)} Coba Kirim Ulang</button></div>` : ''}
              </div>
            </div>
          </div>
        `;
      }

      const checklistHtml = Array.isArray(m.checklist) && m.checklist.length > 0
        ? `<ul class="aiws-checklist">${m.checklist.map(item => `<li><span class="aichat-check-badge">${uiIcon('check', 12)}</span><span>${formatRichInlineText(item)}</span></li>`).join('')}</ul>`
        : '';

      const followHtml = m.followUpQuestion
        ? `<div class="aiws-followup">${renderRichMarkdownHtml(m.followUpQuestion)}</div>`
        : '';

      let actionBarHtml = '';
      if (m.action && (m.action.type === 'create_letter' || m.action.type === 'edit_letter')) {
        const status = m.action.status || 'pending';
        const isCreate = m.action.type === 'create_letter';
        const diffOpen = expandedDiffIds.has(m.id);
        let diffHtml = '';
        if (diffOpen) {
          const items = computeDryRunChangesForMessage(m.action, session.targetWorkspace);
          diffHtml = `
            <div class="aichat-diff-box aiws-diff-box">
              <div class="aichat-diff-title">${isCreate ? 'Ringkasan Draf Dokumen Siap Diterapkan' : 'Rincian Perubahan (Sebelum → Sesudah)'}</div>
              ${items.length === 0
                ? '<div class="aichat-diff-empty">Semua struktur blok &amp; format siap diperbarui.</div>'
                : items.slice(0, 12).map(ch => `
                    <div class="aichat-diff-row">
                      <strong>${esc(ch.targetLabel || 'Bagian')}</strong>
                      <div class="aichat-diff-vals">
                        ${ch.before && ch.before !== '-' ? `<span class="diff-old">${esc(String(ch.before).slice(0, 90))}</span> → ` : ''}
                        <span class="diff-new">${esc(String(ch.after || '').slice(0, 110))}</span>
                      </div>
                    </div>
                  `).join('')}
            </div>
          `;
        }

        if (status === 'applied') {
          const hasUndo = sharedUndoMap.has(m.id);
          const appliedWsLabel = m.action.appliedWorkspace === 'canvas' ? 'di Lembar Kerja' : 'di Word Pro';
          actionBarHtml = `
            <div class="aiws-doc-action-bar">
              <span class="aiws-applied-pill">${uiIcon('check', 13)} Sudah Diterapkan ${appliedWsLabel}</span>
              <button type="button" class="aiws-btn-sec" data-msg-act="toggle-diff" data-msg-id="${esc(m.id)}">${uiIcon('eye', 13)} ${diffOpen ? 'Tutup Rincian' : 'Lihat Perubahan'}</button>
              ${hasUndo ? `<button type="button" class="aiws-btn-sec" data-msg-act="undo" data-msg-id="${esc(m.id)}">${uiIcon('rotateCcw', 13)} Undo AI Edit</button>` : ''}
              <button type="button" class="aiws-btn-sec" data-msg-act="open-editor" data-ws="${esc(m.action.appliedWorkspace || 'smart-canvas')}">${uiIcon('externalLink', 13)} Buka Editor</button>
            </div>
            ${diffHtml}
          `;
        } else if (status === 'no_changes') {
          actionBarHtml = `
            <div class="aiws-doc-action-bar">
              <span class="aiws-neutral-pill">${uiIcon('alertTriangle', 13)} Tidak ada bagian dokumen yang berubah</span>
              <button type="button" class="aiws-btn-sec" data-msg-act="retry-comprehensive" data-msg-id="${esc(m.id)}">${uiIcon('wand', 13)} Edit Ulang Menyeluruh</button>
            </div>
          `;
        } else if (status === 'rejected') {
          actionBarHtml = `
            <div class="aiws-doc-action-bar">
              <span class="aiws-muted-pill">${uiIcon('x', 13)} Perubahan ditolak</span>
            </div>
          `;
        } else {
          actionBarHtml = `
            <div class="aiws-doc-action-bar">
              <button type="button" class="aiws-btn-primary" data-msg-act="apply" data-msg-id="${esc(m.id)}" data-ws="smart-canvas">
                ${uiIcon(isCreate ? 'doc' : 'check', 14)}
                <span>${isCreate ? 'Buat di Word Pro' : 'Terapkan Perubahan AI'}</span>
              </button>
              <button type="button" class="aiws-btn-sec" data-msg-act="toggle-diff" data-msg-id="${esc(m.id)}">${uiIcon('eye', 13)} ${diffOpen ? 'Tutup Rincian' : 'Lihat Pratinjau'}</button>
              <button type="button" class="aiws-btn-sec is-danger-ghost" data-msg-act="reject" data-msg-id="${esc(m.id)}">${uiIcon('x', 13)} Tolak</button>
            </div>
            ${diffHtml}
          `;
        }
      }

      let outlineHtml = '';
      if (m.letterOutline && typeof m.letterOutline === 'object') {
        const out = m.letterOutline;
        outlineHtml = `
          <div class="aiws-outline-card">
            <div class="aichat-outline-head">
              <strong>Kerangka: ${esc(out.letterTitle || 'Surat Resmi')}</strong>
            </div>
            ${out.tujuan ? `<div class="aichat-outline-meta">Tujuan: <strong>${esc(out.tujuan)}</strong></div>` : ''}
            ${Array.isArray(out.mainPoints) && out.mainPoints.length > 0 ? `<ul class="aichat-outline-list">${out.mainPoints.map(p => `<li>${esc(p)}</li>`).join('')}</ul>` : ''}
            <div class="aichat-outline-actions">
              <button type="button" class="aiws-btn-primary" data-outline-draft="${esc(m.id)}">${uiIcon('sparkle', 13)} Buatkan Draf Lengkap</button>
            </div>
          </div>
        `;
      }

      const quickRepliesHtml = Array.isArray(m.quickReplies) && m.quickReplies.length > 0
        ? `<div class="aichat-quickreplies-row">${m.quickReplies.map(qr => `<button type="button" class="aichat-qr-chip" data-quick-reply="${esc(qr)}">${esc(qr)}</button>`).join('')}</div>`
        : '';

      return `
        <div class="aiws-msg-row is-assistant">
          <div class="aiws-avatar is-bot" title="${esc(m.modelLabel || 'AI Asisten')}">${uiIcon('sparkle', 16)}</div>
          <div class="aiws-msg-body">
            <div class="aiws-bubble is-assistant">
              <div class="aiws-md-content">${renderRichMarkdownHtml(m.text)}</div>
              ${checklistHtml}
              ${outlineHtml}
              ${followHtml}
              ${actionBarHtml}
              ${quickRepliesHtml}
              <div class="aiws-msg-footer">
                <span class="aiws-msg-time">${esc(timeTxt)}${m.modelLabel ? ` &bull; ${esc(m.modelLabel)}` : ''}</span>
                <div class="aiws-msg-tools">
                  <button type="button" class="aiws-tool-btn" data-msg-act="copy" data-msg-id="${esc(m.id)}" title="Salin respons" aria-label="Salin respons">${uiIcon('copy', 13)} <span>Salin</span></button>
                  ${m.id === lastAssistantId ? `<button type="button" class="aiws-tool-btn" data-chat-act="regenerate" title="Buat ulang respons terakhir" aria-label="Buat ulang">${uiIcon('refresh', 13)} <span>Ulangi</span></button>` : ''}
                </div>
              </div>
            </div>
          </div>
        </div>
      `;
    });

    if (isGenerating) {
      const progLabel = generationProgress?.label || 'AI sedang menganalisis konteks & menyusun respons...';
      const progPct = Number.isFinite(generationProgress?.percent) ? Math.max(4, Math.min(100, generationProgress.percent)) : 0;
      parts.push(`
        <div class="aiws-msg-row is-assistant">
          <div class="aiws-avatar is-bot">${uiIcon('sparkle', 16)}</div>
          <div class="aiws-msg-body">
            <div class="aiws-bubble is-assistant is-typing">
              <div class="aichat-typing-dots"><span></span><span></span><span></span></div>
              <div class="aiws-typing-meta">
                <span class="aichat-typing-label" data-progress-label="1">${esc(progLabel)}</span>
                ${progPct > 0 ? `
                  <div class="aichat-progress-wrap">
                    <div class="aichat-progress-track"><div class="aichat-progress-fill" data-progress-fill="1" style="width:${progPct}%;"></div></div>
                    <span class="aichat-progress-pct" data-progress-pct="1">${progPct}%</span>
                  </div>
                ` : ''}
              </div>
              <button type="button" class="aichat-btn-stop" data-chat-act="abort">${uiIcon('stopSquare', 12)} Hentikan</button>
            </div>
          </div>
        </div>
      `);
    }

    return parts.join('');
  }

  function renderSidebarSessionsHtml(sessions, activeSession) {
    const stats = computeChatMemoryStats(sessions);
    const filtered = filterChatSessions(sessions, { folder: currentFolder, query: searchQuery });
    const pinnedList = filtered.filter(s => s.pinned && currentFolder !== CHAT_FOLDERS.TRASH && currentFolder !== CHAT_FOLDERS.ARCHIVED);
    const otherList = filtered.filter(s => !pinnedList.includes(s));

    if (!isFull) {
      const renderSessionRow = (s) => {
        const isActive = activeSession && s.id === activeSession.id;
        const timeLabel = formatChatTimestamp(s.updatedAt || s.createdAt);
        return `
          <div class="aichat-session-item ${isActive ? 'is-active' : ''}" data-session-id="${esc(s.id)}">
            <button type="button" class="aichat-session-main" data-select-session="${esc(s.id)}" title="${esc(s.title)}">
              <span class="aichat-session-title">${s.pinned ? `${uiIcon('pin', 11)} ` : ''}${esc(s.title)}</span>
              <span class="aichat-session-time">${esc(timeLabel)}${isActive ? '<i class="aichat-active-dot"></i>' : ''}</span>
            </button>
            <div class="aichat-session-actions">
              ${s.trashed ? `
                <button type="button" data-sess-act="restore" data-session-id="${esc(s.id)}" title="Pulihkan">${uiIcon('rotateCcw', 12)}</button>
                <button type="button" data-sess-act="purge" data-session-id="${esc(s.id)}" title="Hapus Permanen">${uiIcon('x', 12)}</button>
              ` : `
                <button type="button" data-sess-act="pin" data-session-id="${esc(s.id)}" title="${s.pinned ? 'Lepas Pin' : 'Pin Chat'}">${uiIcon('pin', 12)}</button>
                <button type="button" data-sess-act="rename" data-session-id="${esc(s.id)}" title="Ganti Judul">${uiIcon('edit', 12)}</button>
                <button type="button" data-sess-act="trash" data-session-id="${esc(s.id)}" title="Hapus">${uiIcon('trash', 12)}</button>
              `}
            </div>
          </div>
        `;
      };

      const foldersHtml = [
        { id: CHAT_FOLDERS.ALL, label: 'Semua Chat', icon: 'messageSquare', count: stats.allCount },
        { id: CHAT_FOLDERS.PINNED, label: 'Dipin', icon: 'pin', count: stats.pinnedCount },
        { id: CHAT_FOLDERS.RECENT, label: 'Terbaru', icon: 'clock', count: stats.recentCount },
        { id: CHAT_FOLDERS.ARCHIVED, label: 'Arsip', icon: 'archive', count: stats.archivedCount },
        { id: CHAT_FOLDERS.TRASH, label: 'Sampah', icon: 'trash', count: stats.trashCount }
      ].map(f => `
        <button type="button" class="aichat-folder-btn ${currentFolder === f.id ? 'is-active' : ''}" data-folder="${f.id}">
          <span class="aichat-folder-lead">${uiIcon(f.icon, 13)}<span>${f.label}</span></span>
          ${f.count > 0 ? `<span class="aichat-folder-badge">${f.count}</span>` : ''}
        </button>
      `).join('');

      return `
        <aside class="aichat-sidebar ${mobileSidebarOpen ? 'is-open' : ''}">
          <div class="aichat-sidebar-top">
            <button type="button" class="aichat-new-btn" data-chat-act="new-chat">
              ${uiIcon('plus', 15)} <span>Chat Baru</span>
            </button>
            <div class="aichat-search-wrap">
              <input type="search" class="aichat-search-input" data-chat-search="1" value="${esc(searchQuery)}" placeholder="Cari percakapan..." aria-label="Cari percakapan">
            </div>
            <nav class="aichat-folders-nav">
              ${foldersHtml}
            </nav>
          </div>

          <div class="aichat-sessions-scroll">
            ${pinnedList.length > 0 ? `
              <div class="aichat-section-group">
                <div class="aichat-section-head">Chat Dipin</div>
                ${pinnedList.map(renderSessionRow).join('')}
              </div>
            ` : ''}
            <div class="aichat-section-group">
              <div class="aichat-section-head">${currentFolder === CHAT_FOLDERS.TRASH ? 'Kotak Sampah' : currentFolder === CHAT_FOLDERS.ARCHIVED ? 'Diarsipkan' : 'Riwayat Terbaru'}</div>
              ${otherList.length > 0
                ? otherList.map(renderSessionRow).join('')
                : '<div class="aichat-empty-list">Belum ada percakapan di kategori ini.</div>'}
            </div>
          </div>

          <div class="aichat-memory-card">
            <div class="aichat-memory-row">
              <span class="aichat-memory-icon">${uiIcon('archive', 16)}</span>
              <div>
                <strong>Memori &amp; Riwayat</strong>
                <small>${stats.totalSaved} chat tersimpan &bull; ${stats.pinnedCount} dipin</small>
              </div>
            </div>
            <div class="aichat-memory-bar"><span style="width:${stats.quotaPct}%"></span></div>
          </div>
        </aside>
        ${mobileSidebarOpen ? '<div class="aichat-sidebar-backdrop" data-chat-act="close-sidebar"></div>' : ''}
      `;
    }

    const folderItems = [
      { id: CHAT_FOLDERS.ALL, label: 'Semua Chat', icon: 'messageSquare', count: stats.allCount },
      { id: CHAT_FOLDERS.PINNED, label: 'Dipin', icon: 'pin', count: stats.pinnedCount },
      { id: CHAT_FOLDERS.RECENT, label: 'Terbaru', icon: 'clock', count: stats.recentCount },
      { id: CHAT_FOLDERS.ARCHIVED, label: 'Arsip', icon: 'archive', count: stats.archivedCount },
      { id: CHAT_FOLDERS.TRASH, label: 'Sampah', icon: 'trash', count: stats.trashCount }
    ];

    const renderFullSessionRow = (s) => {
      const isActive = activeSession && s.id === activeSession.id;
      const timeLabel = formatChatTimestamp(s.updatedAt || s.createdAt);
      const isCtxOpen = openContextMenuSessionId === s.id;
      return `
        <div class="aiws-session-item ${isActive ? 'is-active' : ''}" data-session-id="${esc(s.id)}">
          <button type="button" class="aiws-session-main" data-select-session="${esc(s.id)}" title="${esc(s.title)}">
            <span class="aiws-session-lead-icon">${uiIcon(s.pinned ? 'pin' : 'messageSquare', 13)}</span>
            <span class="aiws-session-title">${esc(s.title)}</span>
            <span class="aiws-session-time">${esc(timeLabel)}</span>
          </button>
          <div class="aiws-ctx-wrap">
            <button type="button" class="aiws-session-more-btn ${isCtxOpen ? 'is-open' : ''}" data-sess-menu="${esc(s.id)}" title="Aksi percakapan" aria-label="Aksi percakapan">
              ${uiIcon('moreHorizontal', 14)}
            </button>
            ${isCtxOpen ? `
              <div class="aiws-ctx-menu" role="menu">
                ${s.trashed ? `
                  <button type="button" data-sess-act="restore" data-session-id="${esc(s.id)}">${uiIcon('rotateCcw', 13)} <span>Pulihkan Chat</span></button>
                  <button type="button" class="is-danger" data-sess-act="purge" data-session-id="${esc(s.id)}">${uiIcon('trash', 13)} <span>Hapus Permanen</span></button>
                ` : `
                  <button type="button" data-sess-act="pin" data-session-id="${esc(s.id)}">${uiIcon('pin', 13)} <span>${s.pinned ? 'Lepas Pin' : 'Pin Percakapan'}</span></button>
                  <button type="button" data-sess-act="rename" data-session-id="${esc(s.id)}">${uiIcon('edit', 13)} <span>Ganti Judul</span></button>
                  <button type="button" data-sess-act="${s.archived ? 'unarchive' : 'archive'}" data-session-id="${esc(s.id)}">${uiIcon('archive', 13)} <span>${s.archived ? 'Keluarkan dari Arsip' : 'Arsipkan'}</span></button>
                  <button type="button" class="is-danger" data-sess-act="trash" data-session-id="${esc(s.id)}">${uiIcon('trash', 13)} <span>Pindah ke Sampah</span></button>
                `}
              </div>
            ` : ''}
          </div>
        </div>
      `;
    };

    const foldersHtml = folderItems.map(f => `
      <button type="button" class="aiws-folder-btn ${currentFolder === f.id ? 'is-active' : ''}" data-folder="${f.id}" title="${esc(f.label)}">
        <span class="aiws-folder-lead">${uiIcon(f.icon, 15)}<span class="aiws-sb-label">${f.label}</span></span>
        ${f.count > 0 ? `<span class="aiws-folder-badge aiws-sb-label">${f.count}</span>` : ''}
      </button>
    `).join('');

    const isCollapsed = Boolean(uiPrefs?.sidebarCollapsed) && !mobileSidebarOpen;
    const isFocusHidden = Boolean(uiPrefs?.focusMode);
    const hasSearchFilter = Boolean(searchQuery.trim());

    return `
      <aside class="aiws-sidebar ${isCollapsed ? 'is-collapsed' : ''} ${mobileSidebarOpen ? 'is-open' : ''} ${isFocusHidden ? 'is-focus-hidden' : ''}" aria-label="Sidebar Riwayat Percakapan">
        <div class="aiws-sidebar-top">
          <div class="aiws-sidebar-action-row">
            <button type="button" class="aiws-new-btn" data-chat-act="new-chat" title="Mulai Percakapan Baru">
              ${uiIcon('plus', 16)} <span class="aiws-sb-label">Chat Baru</span>
            </button>
            <button type="button" class="aiws-sb-collapse-btn" data-chat-act="toggle-sidebar-collapse" title="${isCollapsed ? 'Buka Sidebar Riwayat' : 'Ciutkan Sidebar Riwayat'}" aria-label="${isCollapsed ? 'Buka Sidebar' : 'Ciutkan Sidebar'}">
              ${uiIcon(isCollapsed ? 'chevronRight' : 'chevronLeft', 16)}
            </button>
          </div>
          ${isCollapsed ? `
            <button type="button" class="aiws-rail-icon-btn" data-chat-act="expand-focus-search" title="Cari Percakapan" aria-label="Cari Percakapan">
              ${uiIcon('search', 16)}
            </button>
          ` : `
            <div class="aiws-search-wrap">
              <span class="aiws-search-ico">${uiIcon('search', 14)}</span>
              <input type="search" class="aiws-search-input" data-chat-search="1" value="${esc(searchQuery)}" placeholder="Cari percakapan..." aria-label="Cari percakapan">
              ${hasSearchFilter ? `<button type="button" class="aiws-search-clear" data-chat-act="clear-search" title="Hapus pencarian" aria-label="Hapus pencarian">${uiIcon('x', 12)}</button>` : ''}
            </div>
          `}
          <nav class="aiws-folders-nav">
            ${foldersHtml}
          </nav>
        </div>

        <div class="aiws-sessions-scroll">
          ${!isCollapsed ? `
            ${pinnedList.length > 0 ? `
              <div class="aiws-section-group">
                <div class="aiws-section-head">Chat Dipin</div>
                ${pinnedList.map(renderFullSessionRow).join('')}
              </div>
            ` : ''}
            <div class="aiws-section-group">
              <div class="aiws-section-head">${currentFolder === CHAT_FOLDERS.TRASH ? 'Kotak Sampah' : currentFolder === CHAT_FOLDERS.ARCHIVED ? 'Diarsipkan' : 'Riwayat Percakapan'}</div>
              ${otherList.length > 0
                ? otherList.map(renderFullSessionRow).join('')
                : `<div class="aiws-empty-list">${hasSearchFilter
                    ? `Tidak ditemukan chat untuk "${esc(searchQuery)}". <button type="button" class="aichat-link-btn" data-chat-act="clear-search">Reset</button>`
                    : 'Belum ada percakapan di kategori ini.'}</div>`}
            </div>
          ` : ''}
        </div>

        <div class="aiws-memory-card" title="Memori &amp; Riwayat: ${stats.totalSaved} chat tersimpan (${stats.quotaPct}%)">
          <div class="aiws-memory-row">
            <span class="aiws-memory-icon">${uiIcon('archive', 16)}</span>
            <div class="aiws-sb-label">
              <strong>Memori &amp; Riwayat</strong>
              <small>${stats.totalSaved} chat tersimpan &bull; ${stats.pinnedCount} dipin</small>
            </div>
          </div>
          <div class="aiws-memory-bar aiws-sb-label"><span style="width:${stats.quotaPct}%"></span></div>
        </div>
      </aside>
      ${mobileSidebarOpen ? '<div class="aiws-backdrop" data-chat-act="close-sidebar"></div>' : ''}
    `;
  }

  function renderAll() {
    if (isFull) {
      const curComposer = rootEl.querySelector('[data-chat-input="1"]');
      if (curComposer) {
        draftPromptText = curComposer.value;
      }
    }
    const activeSession = store.getActiveChatSession();
    const sessions = store.getChatSessions();
    const apiVault = store.getApiVault();
    const activeApi = store.getActiveApi();
    const selectedApiId = activeSession.activeModelId || activeApi?.id || apiVault[0]?.id || '';
    const autoApply = store.getChatAutoApply();
    const kbStats = store.getSmartAiReferencesForPrompt('', 1);
    const activeWs = getPreferredWorkspace();
    const docSnapInfo = buildActiveSnapshotFromStore(activeWs);

    const selectedAiMode = ['smart_consult', 'consult', 'direct_apply'].includes(activeSession.aiInteractionMode)
      ? activeSession.aiInteractionMode
      : 'smart_consult';
    const aiModeOptionsHtml = `
      <option value="smart_consult" ${selectedAiMode === 'smart_consult' ? 'selected' : ''}>Mode: Cerdas</option>
      <option value="consult" ${selectedAiMode === 'consult' ? 'selected' : ''}>Mode: Diskusi</option>
      <option value="direct_apply" ${selectedAiMode === 'direct_apply' ? 'selected' : ''}>Mode: Eksekusi</option>
    `;

    const selectedUnitPref = activeSession.targetUnitPreference || 'auto';
    const unitOptionsHtml = `
      <option value="auto" ${selectedUnitPref === 'auto' ? 'selected' : ''}>Sekolah: Auto</option>
      <option value="smp" ${selectedUnitPref === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
      <option value="smk" ${selectedUnitPref === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari</option>
    `;

    const modelOptionsHtml = apiVault.length > 0
      ? apiVault.map(api =>
          `<option value="${esc(api.id)}" ${api.id === selectedApiId ? 'selected' : ''}>${esc(api.label || api.model)} (${esc(String(api.provider || 'AI').toUpperCase())})</option>`
        ).join('')
      : '<option value="">Belum ada API aktif</option>';

    const renderVaultFolderPickerHtml = () => {
      if (!vaultFolderPickerOpen) return '';
      const gDocs = typeof store.getGeneralDocuments === 'function' ? store.getGeneralDocuments() : [];
      const counts = new Map();
      for (const d of gDocs) {
        const fName = String(d?.folder || d?.category || 'Umum').trim();
        counts.set(fName, (counts.get(fName) || 0) + 1);
      }
      const folderEntries = [...counts.entries()].sort((a, b) => a[0].localeCompare(b[0], 'id'));
      return `
        <div class="aichat-vault-picker">
          <div class="aichat-vault-picker-head">
            <span>${uiIcon('archive', 13)} Pilih Folder Gudang Dokumen untuk Dianalisa AI</span>
            <button type="button" data-chat-act="toggle-vault-folder-picker" title="Tutup">${uiIcon('x', 12)}</button>
          </div>
          ${gDocs.length === 0
            ? '<div class="aichat-vault-picker-empty">Gudang Dokumen masih kosong. Silakan unggah berkas di tab Gudang Dokumen atau gunakan tombol Folder Lokal.</div>'
            : `<div class="aichat-vault-picker-list">
                <button type="button" class="aichat-vault-folder-item is-all" data-pick-vault-folder="__ALL__">
                  <span>${uiIcon('layers', 13)} Semua Isi Gudang Dokumen</span>
                  <span class="aichat-vault-count">${gDocs.length} berkas</span>
                </button>
                ${folderEntries.map(([fname, cnt]) => `
                  <button type="button" class="aichat-vault-folder-item" data-pick-vault-folder="${esc(fname)}">
                    <span>${uiIcon('vault', 13)} ${esc(fname)}</span>
                    <span class="aichat-vault-count">${cnt} berkas</span>
                  </button>
                `).join('')}
              </div>`}
        </div>
      `;
    };

    const isFolderBatch = Boolean(pendingFolderManifest) || pendingAttachments.length > 3;
    const pendingAttHtml = (pendingAttachments.length > 0 || pendingFolderManifest)
      ? `<div class="aichat-pending-atts">
          ${isFolderBatch
            ? `<span class="aichat-pending-chip is-folder" title="${esc((pendingFolderManifest?.treeLines || []).slice(0, 12).join('\n'))}">
                ${uiIcon('vault', 12)}
                <span>Folder: <strong>${esc(pendingFolderManifest?.folderName || 'Kumpulan Berkas')}</strong> &bull; ${pendingAttachments.length} berkas siap analisa</span>
                <span class="aichat-att-ocr-badge is-done">${pendingFolderManifest?.source === 'vault_folder' ? 'Gudang OK' : 'Ekstrak OK'}</span>
                <button type="button" data-clear-folder-atts="1" title="Bersihkan pilihan folder">${uiIcon('x', 11)}</button>
              </span>`
            : pendingAttachments.map(a => `
              <span class="aichat-pending-chip" title="${esc(a.summaryLabel || a.name)}">
                ${a.previewDataUrl ? `<img class="aichat-pending-thumb" src="${esc(a.previewDataUrl)}" alt="${esc(a.name)}" />` : uiIcon('paperclip', 12)}
                <span>${esc(a.name)} (${a.sizeKb} KB)</span>
                ${a.ocrText ? '<span class="aichat-att-ocr-badge is-done">OCR OK</span>' : (a.needsOcr ? '<span class="aichat-att-ocr-badge">Siap OCR</span>' : (a.extractedText ? '<span class="aichat-att-ocr-badge is-done">Teks OK</span>' : ''))}
                <button type="button" data-remove-att="${esc(a.id)}" title="Hapus lampiran">${uiIcon('x', 11)}</button>
              </span>`).join('')}
          <button type="button" class="aichat-ocr-run-btn" data-chat-act="run-ocr" ${isGenerating ? 'disabled' : ''} title="Jalankan Pindai OCR Vision &amp; Ekstrak Teks Terstruktur">
            ${uiIcon('scan', 12)} <span>Pindai OCR</span>
          </button>
        </div>`
      : '';

    const quickCardsHtml = CHAT_QUICK_TEMPLATES.map(t => `
      <button type="button" class="aichat-tpl-card" data-tpl-prompt="${esc(t.prompt)}">
        <span class="aichat-tpl-icon">${renderQuickTplIcon(t.icon)}</span>
        <span class="aichat-tpl-title">${esc(t.title)}</span>
      </button>
    `).join('');

    if (isFull) {
      const vaultTemplates = (store.getState().letterVault || []).slice(0, 8);
      const isRightOpen = Boolean(uiPrefs?.rightPanelOpen) && !uiPrefs?.focusMode;
      const isFocus = Boolean(uiPrefs?.focusMode);
      const isWide = uiPrefs?.widthMode === 'wide';

      const tplPopoverHtml = templatePopoverOpen ? `
        <div class="aiws-tpl-popover" role="dialog" aria-label="Pilih Saran Cepat atau Template">
          <div class="aiws-tpl-pop-head">
            <strong>Saran Cepat &amp; Template</strong>
            <button type="button" class="aichat-link-btn" data-chat-act="open-vault">Buka Gudang →</button>
          </div>
          <div class="aiws-tpl-pop-grid">
            ${CHAT_QUICK_TEMPLATES.map(t => `
              <button type="button" class="aiws-tpl-pop-item" data-tpl-prompt="${esc(t.prompt)}">
                ${renderQuickTplIcon(t.icon)}
                <span>${esc(t.title)}</span>
              </button>
            `).join('')}
          </div>
          ${vaultTemplates.length > 0 ? `
            <div class="aiws-tpl-pop-sub">Template Gudang Surat</div>
            <div class="aiws-tpl-pop-vault">
              ${vaultTemplates.slice(0, 5).map(v => {
                const vLabel = v.title || v.name || 'Template';
                return `
                  <button type="button" class="aiws-tpl-pop-row" data-tpl-prompt="Buatkan surat baru dengan mengacu pada struktur dan gaya template Gudang Surat berjudul '${esc(vLabel)}'.">
                    ${uiIcon('doc', 13)} <span>${esc(vLabel)}</span>
                  </button>
                `;
              }).join('')}
            </div>
          ` : ''}
        </div>
      ` : '';

      const settingsPopoverHtml = settingsPopoverOpen ? `
        <div class="aiws-settings-backdrop" data-chat-act="close-settings-sheet"></div>
        <div class="aiws-settings-sheet" role="dialog" aria-label="Pengaturan AI Asisten">
          <div class="aiws-sheet-head">
            <strong>Pengaturan AI &amp; Workspace</strong>
            <button type="button" class="aiws-icon-btn" data-chat-act="close-settings-sheet" aria-label="Tutup">${uiIcon('x', 16)}</button>
          </div>
          <div class="aiws-sheet-grid">
            <label class="aiws-sheet-field">
              <span>Model &amp; Provider AI</span>
              <select class="aiws-sheet-select" data-chat-select="model">${modelOptionsHtml}</select>
            </label>
            <label class="aiws-sheet-field">
              <span>Mode Interaksi AI</span>
              <select class="aiws-sheet-select" data-chat-select="ai-mode">${aiModeOptionsHtml}</select>
            </label>
            <label class="aiws-sheet-field">
              <span>Unit Sekolah</span>
              <select class="aiws-sheet-select" data-chat-select="unit">${unitOptionsHtml}</select>
            </label>
            <label class="aiws-sheet-field">
              <span>Target Dokumen</span>
              <select class="aiws-sheet-select" data-chat-select="workspace">
                <option value="smart-canvas" ${activeSession.targetWorkspace !== 'none' ? 'selected' : ''}>Target: Word Pro</option>
                <option value="none" ${activeSession.targetWorkspace === 'none' ? 'selected' : ''}>Konsultasi Umum</option>
              </select>
            </label>
            <label class="aiws-sheet-check">
              <input type="checkbox" data-chat-toggle="auto-apply" ${autoApply ? 'checked' : ''}>
              <span>Auto Terapkan ke Word Pro</span>
            </label>
            <div class="aiws-sheet-segs">
              <button type="button" class="aiws-seg-btn ${!isWide ? 'is-active' : ''}" data-chat-act="set-width-normal">Tampilan Normal</button>
              <button type="button" class="aiws-seg-btn ${isWide ? 'is-active' : ''}" data-chat-act="set-width-wide">Tampilan Lebar</button>
            </div>
            <button type="button" class="aiws-seg-btn ${isFocus ? 'is-active' : ''}" data-chat-act="toggle-focus-mode">
              ${uiIcon(isFocus ? 'compress' : 'expand', 14)} <span>${isFocus ? 'Keluar Mode Fokus' : 'Aktifkan Mode Fokus'}</span>
            </button>
          </div>
        </div>
      ` : '';

      const rightPanelHtml = isRightOpen ? `
        <div class="aiws-right-backdrop" data-chat-act="close-right-panel"></div>
        <aside class="aiws-right-panel" aria-label="Panel Aksi Cepat &amp; Template">
          <div class="aiws-right-head">
            <span class="aiws-right-title">${uiIcon('bolt', 15)} Aksi Cepat &amp; Template</span>
            <button type="button" class="aiws-icon-btn" data-chat-act="close-right-panel" title="Tutup Panel Kanan" aria-label="Tutup Panel Kanan">
              ${uiIcon('x', 15)}
            </button>
          </div>
          <div class="aiws-right-scroll">
            <div class="aiws-right-card">
              <div class="aiws-right-sec-title">Aksi Cepat</div>
              <div class="aiws-quick-act-list">
                ${AIWS_RIGHT_QUICK_ACTIONS.map(act => `
                  <button type="button" class="aiws-quick-act-btn" data-aiws-quick="${esc(act.id)}">
                    <span class="aiws-quick-act-ico">${uiIcon(act.icon, 15)}</span>
                    <span>${esc(act.label)}</span>
                  </button>
                `).join('')}
              </div>
            </div>

            <div class="aiws-right-card">
              <div class="aiws-right-sec-row">
                <span class="aiws-right-sec-title">Saran Template Surat</span>
              </div>
              <div class="aiws-quick-act-list">
                ${CHAT_QUICK_TEMPLATES.map(t => `
                  <button type="button" class="aiws-quick-act-btn" data-tpl-prompt="${esc(t.prompt)}">
                    <span class="aiws-quick-act-ico">${renderQuickTplIcon(t.icon)}</span>
                    <span>${esc(t.title)}</span>
                  </button>
                `).join('')}
              </div>
            </div>

            <div class="aiws-right-card">
              <div class="aiws-right-sec-row">
                <span class="aiws-right-sec-title">Template Gudang (${vaultTemplates.length})</span>
                <button type="button" class="aichat-link-btn" data-chat-act="open-vault">Semua &rarr;</button>
              </div>
              ${vaultTemplates.length > 0 ? `
                <div class="aiws-vault-tpl-list">
                  ${vaultTemplates.map(v => {
                    const vLabel = v.title || v.name || 'Template Surat';
                    return `
                      <button type="button" class="aiws-vault-tpl-btn" data-tpl-prompt="Buatkan surat baru dengan mengacu pada struktur dan gaya template Gudang Surat berjudul '${esc(vLabel)}'." title="${esc(vLabel)}">
                        <span class="aiws-doc-badge">W</span>
                        <span>${esc(vLabel)}</span>
                      </button>
                    `;
                  }).join('')}
                </div>
              ` : '<div class="aiws-empty-list">Belum ada template tersimpan di Gudang Surat.</div>'}
            </div>
          </div>
        </aside>
      ` : '';

      rootEl.innerHTML = `
        <div class="aichat-page-shell aiws-page ${isFocus ? 'is-focus-mode' : ''}">
          <div class="aiws-workspace">
            ${renderSidebarSessionsHtml(sessions, activeSession)}

            <section class="aiws-main">
              <header class="aiws-topbar">
                <div class="aiws-topbar-left">
                  <button type="button" class="aiws-mobile-hist-btn" data-chat-act="open-sidebar" title="Riwayat Percakapan" aria-label="Buka Riwayat Percakapan">
                    ${uiIcon('history', 16)}
                  </button>
                  ${isFocus ? `
                    <button type="button" class="aiws-focus-exit-btn" data-chat-act="toggle-focus-mode" title="Tampilkan Sidebar &amp; Panel">
                      ${uiIcon('compress', 14)} <span>Keluar Fokus</span>
                    </button>
                  ` : ''}
                  <span class="aiws-brand-mark" aria-hidden="true">${uiIcon('sparkle', 16)}</span>
                  <div class="aiws-brand-meta">
                    <h2>AI Asisten</h2>
                    <span class="aiws-ctx-chip" title="${kbStats.totalKnowledgeCount} arsip &bull; ${kbStats.masterCount} master">
                      ${docSnapInfo.hasContent ? esc(docSnapInfo.snapshot?.letterTitle || 'Dokumen Aktif') : `${kbStats.totalKnowledgeCount} arsip siap`}
                    </span>
                  </div>
                </div>

                <div class="aiws-topbar-right">
                  <div class="aiws-model-group">
                    <select class="aiws-select aiws-model-select" data-chat-select="model" aria-label="Pilih Model AI">${modelOptionsHtml}</select>
                    <span class="aiws-status-pill ${isGenerating ? 'is-busy' : ''}"><i></i><span>${isGenerating ? 'Memproses' : 'Aktif'}</span></span>
                  </div>

                  <div class="aiws-desktop-controls">
                    <select class="aiws-select" data-chat-select="ai-mode" aria-label="Mode AI">${aiModeOptionsHtml}</select>
                    <select class="aiws-select" data-chat-select="unit" aria-label="Sekolah atau Unit">${unitOptionsHtml}</select>
                    <select class="aiws-select" data-chat-select="workspace" aria-label="Target Dokumen">
                      <option value="smart-canvas" ${activeSession.targetWorkspace !== 'none' ? 'selected' : ''}>Target: Word Pro</option>
                      <option value="none" ${activeSession.targetWorkspace === 'none' ? 'selected' : ''}>Konsultasi Umum</option>
                    </select>
                    <label class="aiws-autoapply-pill" title="Jika aktif, AI langsung menerapkan perubahan ke editor sekaligus mencatat tombol Undo">
                      <input type="checkbox" data-chat-toggle="auto-apply" ${autoApply ? 'checked' : ''}>
                      <span>Auto Terapkan</span>
                    </label>
                  </div>

                  <div class="aiws-toolbar-icons">
                    <button type="button" class="aiws-icon-pill is-hide-sm ${isWide ? 'is-active' : ''}" data-chat-act="toggle-width-mode" title="${isWide ? 'Lebar Normal' : 'Mode Percakapan Lebar'}" aria-label="Ubah Lebar Percakapan">
                      ${uiIcon('columns', 15)} <span class="aiws-pill-txt">${isWide ? 'Lebar' : 'Normal'}</span>
                    </button>
                    <button type="button" class="aiws-icon-pill is-hide-sm ${isFocus ? 'is-active' : ''}" data-chat-act="toggle-focus-mode" title="${isFocus ? 'Keluar Mode Fokus' : 'Mode Fokus'}" aria-label="Mode Fokus">
                      ${uiIcon(isFocus ? 'compress' : 'expand', 15)} <span class="aiws-pill-txt">Fokus</span>
                    </button>
                    <button type="button" class="aiws-icon-pill ${isRightOpen ? 'is-active' : ''}" data-chat-act="toggle-right-panel" title="Panel Aksi Cepat &amp; Template" aria-label="Panel Aksi Cepat &amp; Template">
                      ${uiIcon('bolt', 15)} <span class="aiws-pill-txt">Aksi</span>
                    </button>
                    <div class="aiws-settings-host">
                      <button type="button" class="aiws-icon-pill aiws-settings-trigger ${settingsPopoverOpen ? 'is-active' : ''}" data-chat-act="toggle-settings-sheet" title="Pengaturan AI &amp; Workspace" aria-label="Pengaturan AI &amp; Workspace">
                        ${uiIcon('settings', 16)}
                      </button>
                      ${settingsPopoverHtml}
                    </div>
                  </div>
                </div>
              </header>

              <div class="aiws-thread-wrap">
                <div class="aiws-messages-scroll" data-chat-scroll="1">
                  <div class="aiws-thread-inner ${isWide ? 'is-wide' : 'is-normal'}">
                    ${renderMessagesHtml(activeSession)}
                  </div>
                </div>
                <button type="button" class="aiws-scroll-bottom-btn ${!isUserNearBottom ? 'is-visible' : ''}" data-chat-act="scroll-bottom" title="Gulir ke pesan terbaru" aria-label="Gulir ke pesan terbaru">
                  ${uiIcon('chevronDown', 16)} <span>Pesan Terbaru</span>
                </button>
              </div>

              <div class="aiws-composer-dock">
                <div class="aiws-composer-inner ${isWide ? 'is-wide' : 'is-normal'}">
                  ${renderVaultFolderPickerHtml()}
                  ${pendingAttHtml}

                  <div class="aiws-composer-card">
                    <input type="file" accept="image/*,application/pdf,.pdf,.docx,.xlsx,.xls,.csv,.tsv,.pptx,.txt,.md,.json,.html" class="hidden" data-chat-file="1" multiple>
                    <input type="file" webkitdirectory directory multiple class="hidden" data-chat-folder="1">
                    <input type="file" accept="image/*" class="hidden" data-chat-image="1" multiple>

                    <div class="aiws-input-wrap">
                      <textarea rows="1" class="aiws-input" data-chat-input="1" spellcheck="false" placeholder="Tulis perintah untuk AI..."></textarea>
                      <div class="aiws-composer-helper ${draftPromptText.trim() ? 'hidden' : ''}" data-chat-helper="1">Contoh: Buat surat, proposal, laporan, atau analisis data.</div>
                    </div>

                    <div class="aiws-composer-bar">
                      <div class="aiws-composer-left">
                        <button type="button" class="aiws-cmp-btn" data-chat-act="attach" title="Lampirkan Berkas (PDF, Word, Excel, PPTX, Gambar)" aria-label="Lampirkan berkas">
                          ${uiIcon('paperclip', 18)}
                        </button>
                        <button type="button" class="aiws-cmp-btn" data-chat-act="attach-img" title="Lampirkan Foto / Gambar" aria-label="Lampirkan foto atau gambar">
                          ${uiIcon('image', 18)}
                        </button>
                        <button type="button" class="aiws-cmp-btn" data-chat-act="attach-folder" title="Lampirkan Folder Lokal" aria-label="Lampirkan folder lokal">
                          ${uiIcon('vault', 18)}
                        </button>
                        <button type="button" class="aiws-cmp-btn ${vaultFolderPickerOpen ? 'is-active' : ''}" data-chat-act="toggle-vault-folder-picker" title="Muat Folder Gudang Dokumen / Drive" aria-label="Muat Folder Gudang Dokumen">
                          ${uiIcon('archive', 18)}
                        </button>
                        <div class="aiws-tpl-pop-host">
                          <button type="button" class="aiws-cmp-btn is-tpl ${templatePopoverOpen ? 'is-active' : ''}" data-chat-act="toggle-tpl-popover" title="Pilih Saran Cepat &amp; Template" aria-label="Pilih Template">
                            ${uiIcon('layoutTemplate', 17)} <span class="aiws-cmp-btn-label">Template</span> ${uiIcon('chevronDown', 12)}
                          </button>
                          ${tplPopoverHtml}
                        </div>
                      </div>

                      <div class="aiws-composer-right">
                        ${isGenerating ? `
                          <button type="button" class="aiws-stop-btn" data-chat-act="abort" title="Hentikan AI" aria-label="Hentikan AI">
                            ${uiIcon('stopSquare', 15)} <span>Hentikan</span>
                          </button>
                        ` : `
                          <button type="button" class="aiws-send-btn" data-chat-act="send" title="Kirim Pesan (Enter)" aria-label="Kirim Pesan" ${(!draftPromptText.trim() && pendingAttachments.length === 0) ? 'disabled' : ''}>
                            ${uiIcon('sendOut', 18)}
                          </button>
                        `}
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </section>

            ${rightPanelHtml}
          </div>
        </div>
      `;
    } else {
      // ENTERPRISE AI COPILOT PANEL (KANAN EDITOR)
      const shouldRestoreDrawerFocus = document.activeElement?.getAttribute?.('data-chat-input') === '1'
        && rootEl.contains(document.activeElement);
      rootEl.classList.toggle('is-drawer-wide', drawerWideOpen);
      if (!drawerWideOpen && savedDrawerWidthPx) {
        rootEl.style.width = `${savedDrawerWidthPx}px`;
      } else if (drawerWideOpen) {
        rootEl.style.width = '';
      }

      const contextLabel = COPILOT_CONTEXT_LABELS[activeContextScope] || 'Seluruh Dokumen';
      const contextExtra = activeContextScope === 'selection' && pinnedSelectionText
        ? `: "${pinnedSelectionText.slice(0, 32)}${pinnedSelectionText.length > 32 ? '...' : ''}"`
        : (activeContextScope === 'attached' && pendingAttachments.length > 0
            ? `: ${pendingAttachments.length} berkas`
            : '');

      rootEl.innerHTML = `
        <div class="cp-resize-handle" data-cp-resize="1" title="Seret untuk mengubah lebar panel AI Copilot"></div>
        <header class="cp-header">
          <div class="cp-header-lead">
            <span class="cp-brand-icon">${uiIcon('sparkle', 17)}</span>
            <span class="cp-header-title">AI Copilot</span>
            <span class="cp-status-pill ${isGenerating ? 'is-busy' : ''}"><i></i>${isGenerating ? 'Memproses' : 'Aktif'}</span>
          </div>
          <div class="cp-header-actions">
            <button type="button" class="ws-icon-btn-sm ${drawerHistoryOpen ? 'is-active' : ''}" data-chat-act="toggle-drawer-history" title="Riwayat Percakapan" aria-label="Riwayat Percakapan">
              ${uiIcon('history', 15)}
            </button>
            <button type="button" class="ws-icon-btn-sm" data-chat-act="new-chat" title="Percakapan Baru" aria-label="Percakapan Baru">
              ${uiIcon('plus', 15)}
            </button>
            <button type="button" class="ws-icon-btn-sm" data-chat-act="clear-chat" title="Bersihkan Percakapan" aria-label="Bersihkan Percakapan">
              ${uiIcon('trash', 14)}
            </button>
            <button type="button" class="ws-icon-btn-sm ${isPanelPinned ? 'is-active' : ''}" data-chat-act="toggle-pin" title="${isPanelPinned ? 'Lepas Pin Panel AI' : 'Sematkan Panel AI (Pin)'}" aria-label="Pin Panel">
              ${uiIcon('pin', 14)}
            </button>
            <button type="button" class="ws-icon-btn-sm ${drawerWideOpen ? 'is-active' : ''}" data-chat-act="toggle-drawer-wide" title="${drawerWideOpen ? 'Kembalikan Lebar Panel' : 'Perluas Panel AI'}" aria-label="Perluas Panel">
              ${drawerWideOpen ? uiIcon('compress', 14) : uiIcon('expand', 14)}
            </button>
            <button type="button" class="ws-icon-btn-sm" data-chat-act="close-drawer" title="Tutup Panel AI Copilot" aria-label="Tutup Panel">
              ${uiIcon('x', 15)}
            </button>
          </div>
        </header>

        <!-- 4 Mode Tabs: Buat Dokumen | Edit & Rapikan | Analisis | Template -->
        <div class="cp-mode-tabs" role="tablist" aria-label="Mode AI Copilot">
          <button type="button" role="tab" aria-selected="${activeModeTab === 'create'}" class="cp-mode-tab ${activeModeTab === 'create' ? 'is-active' : ''}" data-cp-mode="create" title="Buat draf dokumen baru dengan AI">
            ${uiIcon('doc', 16)}
            <span>Buat Dokumen</span>
          </button>
          <button type="button" role="tab" aria-selected="${activeModeTab === 'edit'}" class="cp-mode-tab ${activeModeTab === 'edit' ? 'is-active' : ''}" data-cp-mode="edit" title="Edit, rapikan format, &amp; perbaiki PUEBI">
            ${uiIcon('wand', 16)}
            <span>Edit &amp; Rapikan</span>
          </button>
          <button type="button" role="tab" aria-selected="${activeModeTab === 'analyze'}" class="cp-mode-tab ${activeModeTab === 'analyze' ? 'is-active' : ''}" data-cp-mode="analyze" title="Analisis isi &amp; kelengkapan dokumen">
            ${uiIcon('fileSearch', 16)}
            <span>Analisis</span>
          </button>
          <button type="button" role="tab" aria-selected="${activeModeTab === 'template'}" class="cp-mode-tab ${activeModeTab === 'template' ? 'is-active' : ''}" data-cp-mode="template" title="Pilih template surat resmi &amp; Gudang Surat">
            ${uiIcon('layoutTemplate', 16)}
            <span>Template</span>
          </button>
        </div>

        <!-- Model Selector & Document Context Bar -->
        <div class="cp-controls-bar">
          <div class="cp-controls-row">
            <select class="cp-select" data-chat-select="model" title="Pilih Provider &amp; Model AI aktif" aria-label="Model AI">${modelOptionsHtml}</select>
            <select class="cp-select" data-chat-select="context" style="max-width: 142px;" title="Pilih ruang lingkup konteks dokumen yang dikirim ke AI" aria-label="Konteks Dokumen">
              <option value="whole" ${activeContextScope === 'whole' ? 'selected' : ''}>Seluruh Dokumen</option>
              <option value="page" ${activeContextScope === 'page' ? 'selected' : ''}>Halaman Aktif</option>
              <option value="selection" ${activeContextScope === 'selection' ? 'selected' : ''}>Teks Terpilih</option>
              <option value="attached" ${activeContextScope === 'attached' ? 'selected' : ''}>Dokumen Terlampir</option>
              <option value="template" ${activeContextScope === 'template' ? 'selected' : ''}>Template Aktif</option>
              <option value="school" ${activeContextScope === 'school' ? 'selected' : ''}>Data Sekolah</option>
            </select>
          </div>
          <div class="cp-context-collapsible ${cpContextExpanded ? 'is-open' : ''}">
            <button type="button" class="cp-context-summary-btn" data-chat-act="toggle-cp-context" aria-expanded="${cpContextExpanded ? 'true' : 'false'}" title="Klik untuk melihat detail konteks &amp; opsi Tinjau Dulu">
              <span class="cp-context-banner-lead">
                ${uiIcon('layers', 12)}
                <span>Konteks aktif &middot; ${esc(contextLabel)}${esc(contextExtra)}</span>
              </span>
              ${uiIcon('chevronDown', 12)}
            </button>
            ${cpContextExpanded ? `
              <div class="cp-context-detail">
                <div class="cp-context-detail-note">Ruang lingkup: <strong>${esc(contextLabel)}</strong>${esc(contextExtra)}</div>
                <label class="cp-review-toggle" title="Tampilkan pratinjau perbandingan sebelum menerapkan perubahan AI ke dokumen">
                  <input type="checkbox" data-chat-toggle="review-before" ${reviewBeforeApply ? 'checked' : ''}>
                  <span>Tinjau Dulu sebelum terapkan ke editor</span>
                </label>
              </div>
            ` : ''}
          </div>
        </div>

        <div class="cp-stage">
          ${(drawerHistoryOpen || drawerWideOpen) ? `
            <div class="aichat-drawer-sidebar-slot ${drawerWideOpen ? 'is-docked' : 'is-overlay'}">
              ${renderSidebarSessionsHtml(sessions, activeSession)}
            </div>
            ${drawerHistoryOpen && !drawerWideOpen ? '<div class="aichat-sidebar-backdrop is-drawer" data-chat-act="close-drawer-history"></div>' : ''}
          ` : ''}

          <div class="cp-chatcol">
            <div class="cp-messages-scroll" data-chat-scroll="1">
              ${renderDrawerModeContent(activeSession)}
            </div>

            <div class="cp-composer-dock">
              ${renderVaultFolderPickerHtml()}
              ${pendingAttHtml}
              <div class="cp-composer-box">
                <input type="file" accept="image/*,application/pdf,.pdf,.docx,.xlsx,.xls,.csv,.tsv,.pptx,.txt,.md,.json,.html" class="hidden" data-chat-file="1" multiple>
                <input type="file" webkitdirectory directory multiple class="hidden" data-chat-folder="1">
                <input type="file" accept="image/*" class="hidden" data-chat-image="1" multiple>

                <div class="aiws-input-wrap">
                  <textarea rows="1" class="cp-composer-input" data-chat-input="1" spellcheck="false" placeholder="Tulis perintah untuk AI (buat surat, edit, analisis)..."></textarea>
                </div>

                <div class="cp-composer-bar">
                  <div class="aiws-composer-left">
                    <button type="button" class="cp-tool-btn" data-chat-act="attach" title="Lampirkan Berkas (PDF/Word/Excel/PPTX/Gambar)" aria-label="Lampirkan Berkas">
                      ${uiIcon('paperclip', 15)}
                    </button>
                    <button type="button" class="cp-tool-btn" data-chat-act="attach-img" title="Lampirkan Gambar / Foto" aria-label="Lampirkan Gambar">
                      ${uiIcon('image', 15)}
                    </button>
                    <button type="button" class="cp-tool-btn" data-chat-act="attach-folder" title="Lampirkan Folder Lokal untuk Analisa Laporan" aria-label="Lampirkan Folder">
                      ${uiIcon('vault', 15)}
                    </button>
                    <button type="button" class="cp-tool-btn ${vaultFolderPickerOpen ? 'is-active' : ''}" data-chat-act="toggle-vault-folder-picker" title="Muat Folder dari Gudang Dokumen" aria-label="Folder Gudang">
                      ${uiIcon('archive', 15)}
                    </button>
                  </div>

                  <div class="aiws-composer-right">
                    ${isGenerating
                      ? `<button type="button" class="cp-stop-btn" data-chat-act="abort" title="Hentikan Generasi AI" aria-label="Hentikan">${uiIcon('stopSquare', 14)}</button>`
                      : `<button type="button" class="cp-send-btn" data-chat-act="send" title="Kirim ke AI Copilot (Enter)" aria-label="Kirim" ${(!draftPromptText.trim() && pendingAttachments.length === 0) ? 'disabled' : ''}>${uiIcon('sendOut', 15)}</button>`}
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      `;

      bindEvents();
      const scrollEl = rootEl.querySelector('[data-chat-scroll="1"]');
      if (scrollEl && (activeSession?.messages || []).length > 0) {
        scrollEl.scrollTop = scrollEl.scrollHeight;
      }
      if (shouldRestoreDrawerFocus) {
        rootEl.querySelector('[data-chat-input="1"]')?.focus({ preventScroll: true });
      }
      return;
    }

    bindEvents();
    const scrollEl = rootEl.querySelector('[data-chat-scroll="1"]');
    const inpEl = rootEl.querySelector('[data-chat-input="1"]');
    if (inpEl && draftPromptText) {
      inpEl.value = draftPromptText;
      inpEl.style.height = 'auto';
      inpEl.style.height = `${Math.min(168, inpEl.scrollHeight)}px`;
    }
    if (scrollEl) {
      scrollBottomBtnEl = rootEl.querySelector('[data-chat-act="scroll-bottom"]');
      scrollEl.addEventListener('scroll', () => {
        const near = (scrollEl.scrollHeight - scrollEl.scrollTop - scrollEl.clientHeight) < 84;
        isUserNearBottom = near;
        if (scrollBottomBtnEl) {
          scrollBottomBtnEl.classList.toggle('is-visible', !near);
        }
      }, { passive: true });
      if (isUserNearBottom) {
        scrollEl.scrollTop = scrollEl.scrollHeight;
      }
      if (scrollBottomBtnEl) {
        scrollBottomBtnEl.classList.toggle('is-visible', !isUserNearBottom);
      }
    }
  }

  async function applyMessageAction(msgId, explicitWs = '', { silent = false } = {}) {
    const session = store.getActiveChatSession();
    const msg = (session.messages || []).find(m => m.id === msgId);
    if (!msg?.action) return;

    const targetWs = (!isFull && config.editorKind)
      ? config.editorKind
      : (explicitWs || config.editorKind || session.targetWorkspace || 'smart-canvas');
    if (!isFull) {
      drawerWideOpen = false;
      drawerWideStateMap.set(drawerKey, false);
      drawerHistoryOpen = false;
    }
    let applyMeta = null;

    if (config.editorKind && (targetWs === config.editorKind)) {
      const unitCtx = {
        targetUnitId: msg.action.targetUnitId || '',
        schoolProfile: msg.action.schoolProfile || null
      };
      if (msg.action.type === 'create_letter' && typeof config.onApplyCreateDraft === 'function') {
        const draftPayload = {
          ...msg.action.letterDraft,
          ...(unitCtx.targetUnitId ? { _targetUnitId: unitCtx.targetUnitId } : {}),
          ...(unitCtx.schoolProfile ? { _targetSchoolProfile: unitCtx.schoolProfile } : {})
        };
        applyMeta = await config.onApplyCreateDraft(draftPayload, unitCtx);
      } else if (msg.action.type === 'edit_letter' && typeof config.onApplySurgicalEdit === 'function') {
        const editPayload = {
          ...msg.action.editPlan,
          ...(unitCtx.targetUnitId ? { _targetUnitId: unitCtx.targetUnitId } : {}),
          ...(unitCtx.schoolProfile ? { _targetSchoolProfile: unitCtx.schoolProfile } : {})
        };
        applyMeta = await config.onApplySurgicalEdit(editPayload, msg.action.userInstruction || '', unitCtx);
      }
    }

    if (!applyMeta) {
      applyMeta = applyActionToStoreWorkspace(msg.action, targetWs);
    }

    const appliedCount = typeof applyMeta?.appliedCount === 'number'
      ? applyMeta.appliedCount
      : (Array.isArray(applyMeta?.changes) ? applyMeta.changes.length : (msg.action.type === 'create_letter' ? 1 : 0));
    const appliedChanges = Array.isArray(applyMeta?.changes) ? applyMeta.changes : [];
    const appliedWarnings = Array.isArray(applyMeta?.warnings) ? applyMeta.warnings : [];

    if (msg.action.type === 'edit_letter' && appliedCount === 0 && appliedChanges.length === 0) {
      store.updateChatMessage(session.id, msg.id, {
        action: {
          ...msg.action,
          status: 'no_changes',
          appliedWorkspace: targetWs,
          changes: [],
          warnings: appliedWarnings
        }
      });
      if (!silent) {
        showToast('Belum ada teks dokumen yang cocok untuk diubah. Tekan "Edit Ulang Menyeluruh" agar AI memindai seluruh halaman.', 'warning');
      }
      refreshConnectedChatControllers();
      return;
    }

    if (applyMeta?.undoBackup) {
      sharedUndoMap.set(msg.id, applyMeta.undoBackup);
    }

    store.updateChatMessage(session.id, msg.id, {
      action: {
        ...msg.action,
        status: 'applied',
        appliedWorkspace: targetWs,
        changes: appliedChanges,
        warnings: appliedWarnings
      }
    });

    if (!silent) {
      const wsLabel = targetWs === 'canvas' ? 'Lembar Kerja' : 'Word Pro';
      const detailCount = msg.action.type === 'edit_letter' && appliedChanges.length > 0
        ? ` (${appliedChanges.length} bagian diperbarui)`
        : '';
      showToast(`Perubahan AI diterapkan langsung di ${wsLabel}${detailCount}.`, 'success');
    }
    refreshConnectedChatControllers();
  }

  function rejectMessageAction(msgId) {
    const session = store.getActiveChatSession();
    const msg = (session.messages || []).find(m => m.id === msgId);
    if (!msg?.action) return;
    store.updateChatMessage(session.id, msg.id, {
      action: { ...msg.action, status: 'rejected' }
    });
    showToast('Usulan perubahan AI ditolak. Dokumen tidak diubah.', 'info');
    refreshConnectedChatControllers();
  }

  async function undoMessageAction(msgId) {
    const session = store.getActiveChatSession();
    const msg = (session.messages || []).find(m => m.id === msgId);
    const backup = sharedUndoMap.get(msgId);
    if (!msg || !backup) return;

    if (config.editorKind && typeof config.onUndoAction === 'function') {
      config.onUndoAction(backup);
    } else {
      if (backup.prevOpts) {
        store.updateLetterOptions(backup.prevOpts);
      }
      if (backup.workspace === 'canvas' && backup.prevDocument) {
        store.setState({ document: backup.prevDocument, docxViewMode: 'canvas' }, true);
      } else if (backup.prevSmartDocument) {
        store.setState({ smartDocument: backup.prevSmartDocument }, false);
      }
    }

    store.updateChatMessage(session.id, msg.id, {
      action: { ...msg.action, status: 'pending' }
    });
    sharedUndoMap.delete(msgId);
    showToast('Perubahan AI diurungkan. Dokumen dikembalikan ke versi sebelumnya.', 'info');
    refreshConnectedChatControllers();
  }

  async function sendUserPrompt(overrideText = '', { forceExecutionMode = '' } = {}) {
    if (isGenerating) return;
    const inputEl = rootEl.querySelector('[data-chat-input="1"]');
    const text = String(overrideText || inputEl?.value || '').trim();
    if (!text && pendingAttachments.length === 0) {
      showToast('Ketikkan pertanyaan atau instruksi surat terlebih dahulu.', 'warning');
      return;
    }

    const session = store.getActiveChatSession();
    // Di dalam sidebar editor (Lembar Kerja / Word Pro), selalu gunakan mode eksekusi langsung (direct_apply)
    // kecuali tab Analisis aktif — jangan pernah mewarisi mode diskusi dari tab AI Asisten.
    const defaultMode = !isFull
      ? (activeModeTab === 'analyze' ? 'consult' : 'direct_apply')
      : (activeModeTab === 'analyze'
          ? 'consult'
          : (['smart_consult', 'consult', 'direct_apply'].includes(session?.aiInteractionMode) ? session.aiInteractionMode : 'smart_consult'));
    const effectiveMode = forceExecutionMode || defaultMode;
    const attachmentsToSend = [...pendingAttachments];
    const folderManifestToSend = pendingFolderManifest;
    const attMeta = attachmentsToSend.map(({ id, name, mimeType, sizeKb, kind, pageCount, extractionMethod, summaryLabel, needsOcr }) => ({
      id, name, mimeType, sizeKb, kind, pageCount, extractionMethod, summaryLabel, needsOcr
    }));

    if (inputEl && !overrideText) {
      inputEl.value = '';
      draftPromptText = '';
    } else if (isFull) {
      draftPromptText = '';
    }
    pendingAttachments = [];
    pendingFolderManifest = null;
    vaultFolderPickerOpen = false;
    templatePopoverOpen = false;
    settingsPopoverOpen = false;
    isUserNearBottom = true;
    generationProgress = null;

    const userMsg = store.appendChatMessage(session.id, {
      role: 'user',
      text: text || (folderManifestToSend
        ? `Tolong analisa folder "${folderManifestToSend.folderName}" (${attMeta.length} berkas) dan buatkan laporan dokumen lengkap.`
        : `Tolong baca lampiran ${attMeta.map(a => a.name).join(', ')} dan buatkan ringkasan atau tindak lanjut suratnya.`),
      attachments: attMeta.slice(0, 8)
    });

    lastFailedPrompt = '';
    if (!isFull) {
      drawerHistoryOpen = false;
      if (drawerWideOpen && activeModeTab !== 'analyze') {
        drawerWideOpen = false;
        drawerWideStateMap.set(drawerKey, false);
      }
    }
    isGenerating = true;
    activeAbortController = new AbortController();
    renderAll();

    try {
      const latestSession = store.getActiveChatSession();
      const targetWs = getPreferredWorkspace();
      let docSnap = null;
      if (targetWs !== 'none') {
        if (!isFull && activeContextScope === 'page' && typeof config.getActivePageSnapshot === 'function') {
          docSnap = config.getActivePageSnapshot();
        } else {
          docSnap = typeof config.getSnapshot === 'function'
            ? config.getSnapshot()
            : buildActiveSnapshotFromStore(targetWs).snapshot;
        }
      }

      const selectedApiId = rootEl.querySelector('[data-chat-select="model"]')?.value || latestSession.activeModelId || store.getActiveApi()?.id;
      const activeEntry = store.getApiVault().find(v => v.id === selectedApiId) || store.getActiveApi();
      const priorMsgs = (latestSession.messages || []).filter(m => m.id !== userMsg.id);

      const preferredUnitPref = rootEl.querySelector('[data-chat-select="unit"]')?.value || latestSession.targetUnitPreference || 'auto';
      const activeDocForSchool = config.editorKind === 'smart-canvas'
        ? store.getState().smartDocument
        : (config.editorKind === 'canvas' ? store.getState().document : null);
      const activeDocEffectiveSchool = store.getEffectiveSchoolForDocument(activeDocForSchool);

      // Perkaya pesan dengan ruang lingkup konteks dokumen yang dipilih pengguna
      let contextualMessage = userMsg.text;
      if (!isFull) {
        if (activeContextScope === 'selection') {
          const liveSel = pinnedSelectionText || config.getSelectedText?.() || window.getSelection?.()?.toString?.()?.trim() || '';
          if (liveSel) {
            contextualMessage = `[KONTEKS: TEKS TERPILIH]\n"""${liveSel.slice(0, 1200)}"""\n\nInstruksi pengguna: ${userMsg.text}`;
          }
        } else if (activeContextScope === 'page') {
          contextualMessage = `[KONTEKS: HALAMAN AKTIF]\n${userMsg.text}`;
        } else if (activeContextScope === 'attached' && attachmentsToSend.length > 0) {
          contextualMessage = `[KONTEKS: PRIORITASKAN DATA DARI DOKUMEN TERLAMPIR (${attMeta.map(a => a.name).join(', ')}) UNTUK MENYESUAIKAN SELURUH HALAMAN DOKUMEN AKTIF]\n${userMsg.text}`;
        } else if (activeContextScope === 'school') {
          contextualMessage = `[KONTEKS: DATA INSTANSI AKTIF — ${activeDocEffectiveSchool?.schoolName || 'Sekolah'}, Kepsek: ${activeDocEffectiveSchool?.principalName || '-'}]\n${userMsg.text}`;
        } else if (activeContextScope === 'template') {
          const activeEntryVault = store.getActiveVaultEntry(config.editorKind === 'canvas' ? 'standard' : 'smart');
          const activeVaultTitle = activeEntryVault?.title || activeEntryVault?.name;
          if (activeVaultTitle) {
            contextualMessage = `[KONTEKS: TEMPLATE AKTIF "${activeVaultTitle}"]\n${userMsg.text}`;
          }
        }
      }

      const handleGenerationProgress = (prog) => {
        if (!prog) return;
        generationProgress = prog;
        const lblEl = rootEl.querySelector('[data-progress-label="1"]');
        const fillEl = rootEl.querySelector('[data-progress-fill="1"]');
        const pctEl = rootEl.querySelector('[data-progress-pct="1"]');
        if (lblEl && prog.label) {
          lblEl.textContent = prog.label;
          if (fillEl && Number.isFinite(prog.percent)) {
            fillEl.style.width = `${Math.max(4, Math.min(100, prog.percent))}%`;
          }
          if (pctEl && Number.isFinite(prog.percent)) {
            pctEl.textContent = `${Math.round(prog.percent)}%`;
          }
        } else {
          renderAll();
        }
      };

      const res = await callAiChatTurn({
        conversationHistory: priorMsgs,
        userMessage: contextualMessage,
        activeDocumentSnapshot: docSnap,
        targetWorkspace: targetWs,
        schoolProfile: activeDocEffectiveSchool,
        preferredUnitId: preferredUnitPref,
        preferredApiId: selectedApiId,
        attachments: attachmentsToSend.length > 0 ? attachmentsToSend : null,
        attachmentsMeta: attMeta,
        folderManifest: folderManifestToSend,
        executionMode: effectiveMode,
        activeModeTab: !isFull ? activeModeTab : '',
        onProgress: handleGenerationProgress,
        signal: activeAbortController.signal
      });

      let actionObj = null;
      if (res.intent === 'create_letter' && res.letterDraft) {
        actionObj = {
          type: 'create_letter',
          status: 'pending',
          targetWorkspace: targetWs === 'none' ? 'smart-canvas' : targetWs,
          targetUnitId: res.targetUnitId || '',
          schoolProfile: res.schoolProfile || null,
          userInstruction: userMsg.text,
          letterDraft: res.letterDraft
        };
      } else if (res.intent === 'edit_letter' && res.editPlan) {
        actionObj = {
          type: 'edit_letter',
          status: 'pending',
          targetWorkspace: targetWs === 'none' ? 'smart-canvas' : targetWs,
          targetUnitId: res.targetUnitId || '',
          schoolProfile: res.schoolProfile || null,
          userInstruction: userMsg.text,
          editPlan: res.editPlan
        };
      }

      const savedBotMsg = store.appendChatMessage(latestSession.id, {
        role: 'assistant',
        text: res.reply,
        checklist: res.checklist,
        followUpQuestion: res.followUpQuestion,
        ...(Array.isArray(res.quickReplies) && res.quickReplies.length > 0 ? { quickReplies: res.quickReplies } : {}),
        ...(res.letterOutline ? { letterOutline: res.letterOutline } : {}),
        action: actionObj,
        ...(Array.isArray(res.matchedTeachers) && res.matchedTeachers.length > 0 ? { matchedTeachers: res.matchedTeachers } : {}),
        modelLabel: activeEntry?.label?.split('(')[0]?.trim() || activeEntry?.model || 'AI'
      });

      isGenerating = false;
      generationProgress = null;
      activeAbortController = null;
      renderAll();

      // Di sidebar editor (!isFull), terapkan langsung di tempat (in-place) kecuali pengguna mencentang "Tinjau Dulu".
      const shouldAutoApply = Boolean(actionObj && !reviewBeforeApply && (
        !isFull
          ? (effectiveMode === 'direct_apply')
          : (effectiveMode === 'direct_apply' || (effectiveMode === 'smart_consult' && store.getChatAutoApply()))
      ));
      if (shouldAutoApply) {
        await applyMessageAction(savedBotMsg.id, config.editorKind || actionObj.targetWorkspace);
      }
    } catch (err) {
      isGenerating = false;
      generationProgress = null;
      const wasAborted = activeAbortController?.signal?.aborted || String(err?.message || '').includes('dibatalkan');
      activeAbortController = null;
      if (!wasAborted) {
        lastFailedPrompt = userMsg.text;
        store.appendChatMessage(session.id, {
          role: 'assistant',
          isError: true,
          text: `Permintaan belum dapat diproses: ${err.message}`,
          followUpQuestion: 'Periksa koneksi atau ganti model AI pada dropdown di atas, lalu tekan Coba Kirim Ulang.'
        });
        showToast(`AI Copilot: ${err.message}`, 'error');
      }
      renderAll();
    }
  }

  function bindEvents() {
    rootEl.querySelectorAll('[data-chat-act="new-chat"]').forEach(btn => {
      btn.onclick = () => {
        if (isGenerating) activeAbortController?.abort();
        store.createChatSession({ targetWorkspace: getPreferredWorkspace() });
        currentFolder = CHAT_FOLDERS.ALL;
        mobileSidebarOpen = false;
        drawerHistoryOpen = false;
        renderAll();
      };
    });

    rootEl.querySelector('[data-chat-act="clear-chat"]')?.addEventListener('click', () => {
      const sess = store.getActiveChatSession();
      if (!sess || (sess.messages || []).length === 0) {
        showToast('Percakapan sudah kosong.', 'info');
        return;
      }
      if (!confirm('Bersihkan seluruh pesan pada percakapan AI Copilot aktif ini?')) return;
      if (isGenerating) activeAbortController?.abort();
      store.updateChatSession(sess.id, { messages: [] });
      renderAll();
      showToast('Percakapan telah dibersihkan.', 'info');
    });

    rootEl.querySelector('[data-chat-act="toggle-pin"]')?.addEventListener('click', () => {
      isPanelPinned = !isPanelPinned;
      saveCopilotPinned(isPanelPinned);
      config.onPinChange?.(isPanelPinned);
      renderAll();
      showToast(isPanelPinned ? 'Panel AI Copilot disematkan.' : 'Sematkan panel AI dilepas.', 'info');
    });

    rootEl.querySelectorAll('[data-cp-mode]').forEach(btn => {
      btn.onclick = () => {
        activeModeTab = btn.dataset.cpMode || 'create';
        drawerModeTabMap.set(drawerKey, activeModeTab);
        renderAll();
      };
    });

    rootEl.querySelector('[data-chat-select="context"]')?.addEventListener('change', (e) => {
      activeContextScope = e.target.value || 'whole';
      drawerContextMap.set(drawerKey, activeContextScope);
      if (activeContextScope === 'selection') {
        const liveSel = config.getSelectedText?.() || window.getSelection?.()?.toString?.()?.trim() || '';
        if (liveSel) pinnedSelectionText = liveSel;
      }
      renderAll();
    });

    rootEl.querySelector('[data-chat-toggle="review-before"]')?.addEventListener('change', (e) => {
      reviewBeforeApply = Boolean(e.target.checked);
      if (!isFull) {
        drawerReviewBeforeMap.set(drawerKey, reviewBeforeApply);
      } else {
        store.setChatAutoApply(!reviewBeforeApply);
      }
    });

    rootEl.querySelectorAll('[data-chat-act="open-sidebar"]').forEach(btn => {
      btn.onclick = () => {
        mobileSidebarOpen = true;
        renderAll();
      };
    });
    rootEl.querySelectorAll('[data-chat-act="close-sidebar"]').forEach(btn => {
      btn.onclick = () => {
        mobileSidebarOpen = false;
        renderAll();
      };
    });
    rootEl.querySelector('[data-chat-act="toggle-sidebar-collapse"]')?.addEventListener('click', () => {
      if (typeof window !== 'undefined' && window.innerWidth <= 1023 && mobileSidebarOpen) {
        mobileSidebarOpen = false;
      } else {
        updateFullUiPrefs({ sidebarCollapsed: !uiPrefs?.sidebarCollapsed });
      }
      openContextMenuSessionId = '';
      renderAll();
    });
    rootEl.querySelector('[data-chat-act="expand-focus-search"]')?.addEventListener('click', () => {
      updateFullUiPrefs({ sidebarCollapsed: false });
      renderAll();
      rootEl.querySelector('[data-chat-search="1"]')?.focus();
    });
    rootEl.querySelectorAll('[data-chat-act="clear-search"]').forEach(btn => {
      btn.onclick = () => {
        searchQuery = '';
        renderAll();
        rootEl.querySelector('[data-chat-search="1"]')?.focus();
      };
    });
    rootEl.querySelector('[data-chat-act="toggle-width-mode"]')?.addEventListener('click', () => {
      updateFullUiPrefs({ widthMode: uiPrefs?.widthMode === 'wide' ? 'normal' : 'wide' });
      renderAll();
    });
    rootEl.querySelector('[data-chat-act="set-width-normal"]')?.addEventListener('click', () => {
      updateFullUiPrefs({ widthMode: 'normal' });
      renderAll();
    });
    rootEl.querySelector('[data-chat-act="set-width-wide"]')?.addEventListener('click', () => {
      updateFullUiPrefs({ widthMode: 'wide' });
      renderAll();
    });
    rootEl.querySelectorAll('[data-chat-act="toggle-focus-mode"]').forEach(btn => {
      btn.onclick = () => {
        updateFullUiPrefs({ focusMode: !uiPrefs?.focusMode });
        settingsPopoverOpen = false;
        mobileSidebarOpen = false;
        renderAll();
      };
    });
    rootEl.querySelector('[data-chat-act="toggle-right-panel"]')?.addEventListener('click', () => {
      updateFullUiPrefs({ rightPanelOpen: !uiPrefs?.rightPanelOpen });
      templatePopoverOpen = false;
      settingsPopoverOpen = false;
      renderAll();
    });
    rootEl.querySelectorAll('[data-chat-act="close-right-panel"]').forEach(btn => {
      btn.onclick = () => {
        updateFullUiPrefs({ rightPanelOpen: false });
        renderAll();
      };
    });
    rootEl.querySelector('[data-chat-act="toggle-settings-sheet"]')?.addEventListener('click', (e) => {
      e.stopPropagation();
      settingsPopoverOpen = !settingsPopoverOpen;
      templatePopoverOpen = false;
      openContextMenuSessionId = '';
      renderAll();
    });
    rootEl.querySelectorAll('[data-chat-act="close-settings-sheet"]').forEach(btn => {
      btn.onclick = () => {
        settingsPopoverOpen = false;
        renderAll();
      };
    });
    rootEl.querySelector('[data-chat-act="toggle-tpl-popover"]')?.addEventListener('click', (e) => {
      e.stopPropagation();
      templatePopoverOpen = !templatePopoverOpen;
      settingsPopoverOpen = false;
      openContextMenuSessionId = '';
      renderAll();
    });
    rootEl.querySelector('[data-chat-act="scroll-bottom"]')?.addEventListener('click', () => {
      const sc = rootEl.querySelector('[data-chat-scroll="1"]');
      if (sc) {
        sc.scrollTo({ top: sc.scrollHeight, behavior: 'smooth' });
        isUserNearBottom = true;
        scrollBottomBtnEl?.classList.remove('is-visible');
      }
    });
    rootEl.querySelector('[data-chat-act="toggle-drawer-history"]')?.addEventListener('click', () => {
      if (drawerWideOpen) {
        drawerWideOpen = false;
        drawerWideStateMap.set(drawerKey, false);
        drawerHistoryOpen = false;
      } else {
        drawerHistoryOpen = !drawerHistoryOpen;
      }
      renderAll();
    });
    rootEl.querySelector('[data-chat-act="close-drawer-history"]')?.addEventListener('click', () => {
      drawerHistoryOpen = false;
      renderAll();
    });
    rootEl.querySelector('[data-chat-act="toggle-drawer-wide"]')?.addEventListener('click', () => {
      drawerWideOpen = !drawerWideOpen;
      drawerWideStateMap.set(drawerKey, drawerWideOpen);
      drawerHistoryOpen = false;
      renderAll();
    });

    rootEl.querySelector('[data-chat-act="toggle-cp-context"]')?.addEventListener('click', () => {
      cpContextExpanded = !cpContextExpanded;
      renderAll();
    });

    const resizeHandle = rootEl.querySelector('[data-cp-resize="1"]');
    if (resizeHandle) {
      resizeHandle.addEventListener('mousedown', (ev) => {
        ev.preventDefault();
        const startX = ev.clientX;
        const startW = rootEl.getBoundingClientRect().width || savedDrawerWidthPx || 370;
        resizeHandle.classList.add('is-dragging');
        const onMove = (moveEv) => {
          const delta = startX - moveEv.clientX;
          const maxAllowed = Math.min(600, Math.floor((window.innerWidth || 1280) * 0.58));
          const nextW = Math.max(300, Math.min(maxAllowed, Math.round(startW + delta)));
          savedDrawerWidthPx = nextW;
          drawerWideOpen = false;
          rootEl.classList.remove('is-drawer-wide');
          rootEl.style.width = `${nextW}px`;
        };
        const onUp = () => {
          resizeHandle.classList.remove('is-dragging');
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          try { localStorage.setItem('docbuilder_copilot_width_px', String(savedDrawerWidthPx)); } catch {}
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      });
    }

    rootEl.querySelector('[data-chat-act="close-drawer"]')?.addEventListener('click', () => {
      config.onClose?.();
    });
    rootEl.querySelectorAll('[data-chat-act="open-vault"]').forEach(btn => {
      btn.onclick = () => {
        if (typeof config.onOpenVault === 'function') config.onOpenVault();
        else document.querySelector('.nav-tab[data-tab="vault"]')?.click();
      };
    });

    rootEl.querySelector('[data-chat-act="toggle-tpls"]')?.addEventListener('click', () => {
      templatesCollapsed = !templatesCollapsed;
      renderAll();
    });

    rootEl.querySelectorAll('[data-chat-act="abort"]').forEach(btn => {
      btn.onclick = () => {
        activeAbortController?.abort();
        isGenerating = false;
        renderAll();
      };
    });

    rootEl.querySelectorAll('[data-chat-act="retry-last"]').forEach(btn => {
      btn.onclick = () => {
        if (lastFailedPrompt) sendUserPrompt(lastFailedPrompt);
      };
    });

    rootEl.querySelectorAll('[data-chat-act="regenerate"]').forEach(btn => {
      btn.onclick = () => {
        const sess = store.getActiveChatSession();
        const lastUser = [...(sess?.messages || [])].reverse().find(m => m.role === 'user');
        if (lastUser?.text) {
          sendUserPrompt(lastUser.text);
        }
      };
    });

    rootEl.querySelectorAll('[data-folder]').forEach(btn => {
      btn.onclick = () => {
        currentFolder = btn.dataset.folder;
        renderAll();
      };
    });

    const searchInp = rootEl.querySelector('[data-chat-search="1"]');
    if (searchInp) {
      searchInp.oninput = (e) => {
        searchQuery = e.target.value;
        const pos = searchInp.selectionStart || searchQuery.length;
        renderAll();
        const reInp = rootEl.querySelector('[data-chat-search="1"]');
        if (reInp) {
          reInp.focus();
          try { reInp.setSelectionRange(pos, pos); } catch {}
        }
      };
    }

    rootEl.querySelectorAll('[data-select-session]').forEach(btn => {
      btn.onclick = () => {
        store.setActiveChatSession(btn.dataset.selectSession);
        mobileSidebarOpen = false;
        drawerHistoryOpen = false;
        renderAll();
      };
    });

    rootEl.querySelectorAll('[data-sess-menu]').forEach(btn => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const sid = btn.dataset.sessMenu;
        openContextMenuSessionId = openContextMenuSessionId === sid ? '' : sid;
        renderAll();
      };
    });

    rootEl.querySelectorAll('[data-sess-act]').forEach(btn => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const sid = btn.dataset.sessionId;
        const act = btn.dataset.sessAct;
        openContextMenuSessionId = '';
        if (act === 'pin') store.togglePinChatSession(sid);
        else if (act === 'archive') store.archiveChatSession(sid, true);
        else if (act === 'unarchive') store.archiveChatSession(sid, false);
        else if (act === 'trash') store.trashChatSession(sid, true);
        else if (act === 'restore') store.trashChatSession(sid, false);
        else if (act === 'purge') store.deleteChatSessionPermanent(sid);
        else if (act === 'rename') {
          const cur = store.getChatSessions().find(s => s.id === sid);
          const nextTitle = prompt('Judul percakapan:', cur?.title || 'Percakapan');
          if (nextTitle && nextTitle.trim()) {
            store.updateChatSession(sid, { title: nextTitle.trim(), isAutoTitle: false });
          }
        }
        renderAll();
      };
    });

    rootEl.querySelectorAll('[data-chat-select="session"]').forEach(sel => {
      sel.addEventListener('change', (e) => {
        store.setActiveChatSession(e.target.value);
        renderAll();
      });
    });

    rootEl.querySelectorAll('[data-chat-select="model"]').forEach(sel => {
      sel.addEventListener('change', (e) => {
        const apiId = e.target.value;
        store.setActiveApi(apiId);
        const sess = store.getActiveChatSession();
        store.updateChatSession(sess.id, { activeModelId: apiId });
        rootEl.querySelectorAll('[data-chat-select="model"]').forEach(other => {
          if (other !== sel) other.value = apiId;
        });
      });
    });

    rootEl.querySelectorAll('[data-chat-select="workspace"]').forEach(sel => {
      sel.addEventListener('change', (e) => {
        const sess = store.getActiveChatSession();
        store.updateChatSession(sess.id, { targetWorkspace: e.target.value });
        renderAll();
      });
    });

    rootEl.querySelectorAll('[data-chat-select="unit"]').forEach(sel => {
      sel.addEventListener('change', (e) => {
        const sess = store.getActiveChatSession();
        store.updateChatSession(sess.id, { targetUnitPreference: e.target.value });
        renderAll();
      });
    });

    rootEl.querySelectorAll('[data-chat-select="ai-mode"]').forEach(sel => {
      sel.addEventListener('change', (e) => {
        const sess = store.getActiveChatSession();
        store.updateChatSession(sess.id, { aiInteractionMode: e.target.value });
        renderAll();
      });
    });

    rootEl.querySelectorAll('[data-quick-reply]').forEach(btn => {
      btn.onclick = () => sendUserPrompt(btn.dataset.quickReply || '');
    });

    rootEl.querySelectorAll('[data-outline-draft]').forEach(btn => {
      btn.onclick = () => sendUserPrompt(
        'Silakan buatkan draf surat lengkap sesuai kerangka rencana yang sudah disepakati di atas.',
        { forceExecutionMode: isFull ? 'smart_consult' : 'direct_apply' }
      );
    });

    rootEl.querySelectorAll('[data-chat-toggle="auto-apply"]').forEach(chk => {
      chk.addEventListener('change', (e) => {
        const checked = Boolean(e.target.checked);
        store.setChatAutoApply(checked);
        reviewBeforeApply = !checked;
        rootEl.querySelectorAll('[data-chat-toggle="auto-apply"]').forEach(other => {
          if (other !== chk) other.checked = checked;
        });
      });
    });

    rootEl.querySelectorAll('[data-tpl-prompt]').forEach(btn => {
      btn.onclick = () => {
        const promptVal = btn.dataset.tplPrompt || '';
        draftPromptText = promptVal;
        if (templatePopoverOpen || (isFull && uiPrefs?.rightPanelOpen && typeof window !== 'undefined' && window.innerWidth < 1360)) {
          templatePopoverOpen = false;
          if (typeof window !== 'undefined' && window.innerWidth < 1360) {
            updateFullUiPrefs({ rightPanelOpen: false });
          }
          renderAll();
        }
        const inp = rootEl.querySelector('[data-chat-input="1"]');
        if (inp) {
          inp.value = promptVal;
          inp.style.height = 'auto';
          inp.style.height = `${Math.min(168, inp.scrollHeight)}px`;
          inp.focus();
        }
      };
    });

    rootEl.querySelectorAll('[data-aiws-quick]').forEach(btn => {
      btn.onclick = () => {
        const actId = btn.dataset.aiwsQuick;
        const act = AIWS_RIGHT_QUICK_ACTIONS.find(a => a.id === actId);
        if (!act) return;
        if (act.mode === 'nav_mail_merge') {
          if (typeof config.onOpenEditorTab === 'function') config.onOpenEditorTab('mail-merge');
          else document.querySelector('.nav-tab[data-tab="mail-merge"]')?.click();
          return;
        }
        const closeNarrowRight = typeof window !== 'undefined' && window.innerWidth < 1360;
        if (closeNarrowRight) {
          updateFullUiPrefs({ rightPanelOpen: false });
        }
        if (act.mode === 'fill') {
          draftPromptText = act.prompt;
          if (closeNarrowRight) renderAll();
          const inp = rootEl.querySelector('[data-chat-input="1"]');
          if (inp) {
            inp.value = act.prompt;
            inp.style.height = 'auto';
            inp.style.height = `${Math.min(168, inp.scrollHeight)}px`;
            inp.focus();
          }
        } else if (act.mode === 'send_consult') {
          sendUserPrompt(act.prompt, { forceExecutionMode: 'consult' });
        } else {
          sendUserPrompt(act.prompt);
        }
      };
    });

    rootEl.querySelectorAll('[data-copy-code="1"]').forEach(btn => {
      btn.onclick = async () => {
        const codeText = btn.closest('.aiws-code-wrap')?.querySelector('pre code')?.textContent || '';
        if (!codeText) return;
        try {
          await navigator.clipboard.writeText(codeText);
          const prevLabel = btn.textContent;
          btn.textContent = 'Tersalin';
          setTimeout(() => { btn.textContent = prevLabel || 'Salin kode'; }, 1500);
        } catch {
          showToast('Gagal menyalin blok kode.', 'warning');
        }
      };
    });

    rootEl.querySelectorAll('[data-run-prompt]').forEach(btn => {
      btn.onclick = () => {
        const promptText = btn.dataset.runPrompt || '';
        if (promptText) sendUserPrompt(promptText);
      };
    });

    rootEl.querySelectorAll('[data-analyze-prompt]').forEach(btn => {
      btn.onclick = () => {
        const promptText = btn.dataset.analyzePrompt || '';
        if (promptText) sendUserPrompt(promptText, { forceExecutionMode: 'consult' });
      };
    });

    rootEl.querySelectorAll('[data-quick-editor]').forEach(btn => {
      btn.onclick = () => {
        const act = btn.dataset.quickEditor;
        if (typeof config.onQuickAction === 'function') {
          config.onQuickAction(act);
        }
      };
    });

    const fileInput = rootEl.querySelector('[data-chat-file="1"]');
    const folderInput = rootEl.querySelector('[data-chat-folder="1"]');
    const imgInput = rootEl.querySelector('[data-chat-image="1"]');
    rootEl.querySelector('[data-chat-act="attach"]')?.addEventListener('click', () => fileInput?.click());
    rootEl.querySelector('[data-chat-act="attach-folder"]')?.addEventListener('click', () => folderInput?.click());
    rootEl.querySelector('[data-chat-act="attach-img"]')?.addEventListener('click', () => imgInput?.click());
    rootEl.querySelectorAll('[data-chat-act="toggle-vault-folder-picker"]').forEach(btn => {
      btn.onclick = () => {
        vaultFolderPickerOpen = !vaultFolderPickerOpen;
        renderAll();
      };
    });

    const handleAttachFiles = async (fileList, inputElRef) => {
      const files = [...(fileList || [])].slice(0, 40);
      for (const f of files) {
        try {
          const att = await readFileAsAttachment(f);
          pendingAttachments.push(att);
        } catch (err) {
          showToast(err.message, 'error');
        }
      }
      if (inputElRef) inputElRef.value = '';
      renderAll();
    };

    const handleAttachFolder = async (fileList, inputElRef) => {
      const files = [...(fileList || [])];
      if (files.length === 0) return;
      showToast(`Membaca folder (${files.length} item)...`, 'info');
      try {
        const res = await extractLocalFolderFiles(files, { maxFiles: 40 });
        pendingAttachments = res.attachments;
        pendingFolderManifest = res.folderManifest;
        vaultFolderPickerOpen = false;
        if (!isFull) {
          activeContextScope = 'attached';
          drawerContextMap.set(drawerKey, 'attached');
        }
        showToast(
          `Folder "${res.folderManifest.folderName}" dimuat (${res.folderManifest.extractedCount} berkas siap dianalisa).`,
          'success'
        );
      } catch (err) {
        showToast(`Gagal membaca folder: ${err.message}`, 'error');
      } finally {
        if (inputElRef) inputElRef.value = '';
        renderAll();
      }
    };

    fileInput?.addEventListener('change', (e) => handleAttachFiles(e.target.files, fileInput));
    folderInput?.addEventListener('change', (e) => handleAttachFolder(e.target.files, folderInput));
    imgInput?.addEventListener('change', (e) => handleAttachFiles(e.target.files, imgInput));

    rootEl.querySelectorAll('[data-pick-vault-folder]').forEach(btn => {
      btn.onclick = async () => {
        const folderName = btn.dataset.pickVaultFolder;
        vaultFolderPickerOpen = false;
        showToast(`Memuat folder Gudang "${folderName === '__ALL__' ? 'Semua Dokumen' : folderName}"...`, 'info');
        try {
          const res = await loadVaultFolderAttachments(folderName, {
            storeRef: store,
            fetchCloudFileFn: fetchGeneralDocFileCloud,
            maxFiles: 25
          });
          if (res.attachments.length === 0) {
            showToast('Tidak ada berkas di folder tersebut.', 'warning');
          } else {
            pendingAttachments = res.attachments;
            pendingFolderManifest = res.folderManifest;
            if (!isFull) {
              activeContextScope = 'attached';
              drawerContextMap.set(drawerKey, 'attached');
            }
            showToast(
              `${res.attachments.length} berkas dari Gudang Dokumen siap dianalisa AI.`,
              'success'
            );
          }
        } catch (err) {
          showToast(`Gagal memuat folder Gudang: ${err.message}`, 'error');
        }
        renderAll();
      };
    });

    rootEl.querySelector('[data-clear-folder-atts="1"]')?.addEventListener('click', () => {
      pendingAttachments = [];
      pendingFolderManifest = null;
      renderAll();
    });

    const runOcrOnPendingAttachments = async () => {
      if (isGenerating) return;
      if (pendingAttachments.length === 0) {
        fileInput?.click();
        showToast('Pilih foto, PDF, Word, Excel, atau PPTX untuk dipindai OCR terlebih dahulu.', 'info');
        return;
      }
      const session = store.getActiveChatSession();
      const targetAtts = [...pendingAttachments];
      const attMeta = targetAtts.map(({ id, name, mimeType, sizeKb, kind, summaryLabel }) => ({ id, name, mimeType, sizeKb, kind, summaryLabel }));
      store.appendChatMessage(session.id, {
        role: 'user',
        text: `Pindai OCR & analisa isi berkas terlampir: ${attMeta.map((a) => a.name).join(', ')}`,
        attachments: attMeta
      });
      isGenerating = true;
      activeAbortController = new AbortController();
      renderAll();

      try {
        const selectedApiId = rootEl.querySelector('[data-chat-select="model"]')?.value || session.activeModelId || store.getActiveApi()?.id;
        const ocrRes = await runAiDocumentOcr({
          attachments: targetAtts,
          preferredApiId: selectedApiId,
          signal: activeAbortController.signal
        });
        for (const a of pendingAttachments) {
          if (ocrRes.extractedText) {
            a.ocrText = ocrRes.extractedText;
            a.needsOcr = false;
            a.summaryLabel = `${a.name} (OCR Selesai)`;
          }
        }
        const checklist = [
          ocrRes.documentType ? `Jenis: ${ocrRes.documentType}${ocrRes.title ? ` — ${ocrRes.title}` : ''}` : '',
          ...(ocrRes.keyPoints || []).slice(0, 4),
          ...(ocrRes.datesAndNumbers && ocrRes.datesAndNumbers.length > 0 ? [`Data Kunci: ${ocrRes.datesAndNumbers.slice(0, 4).join(' • ')}`] : []),
          ocrRes.tablesSummary && ocrRes.tablesSummary !== '-' ? `Tabel: ${ocrRes.tablesSummary}` : ''
        ].filter(Boolean);

        const replyLines = [
          ocrRes.summary || 'Pemindaian OCR dokumen selesai.',
          ocrRes.extractedText ? `\n**Teks Hasil Pindai OCR:**\n${ocrRes.extractedText.slice(0, 2600)}${ocrRes.extractedText.length > 2600 ? '\n... (teks lengkap tersimpan di konteks lampiran untuk percakapan berikutnya)' : ''}` : ''
        ].filter(Boolean).join('\n');

        store.appendChatMessage(session.id, {
          role: 'assistant',
          text: replyLines,
          checklist,
          quickReplies: (ocrRes.suggestedActions && ocrRes.suggestedActions.length > 0
            ? ocrRes.suggestedActions
            : ['Buatkan surat balasan dari hasil OCR ini', 'Susun menjadi laporan/proposal lengkap', 'Ringkas menjadi poin rapat']
          ).slice(0, 4),
          modelLabel: 'Vision OCR'
        });
      } catch (err) {
        store.appendChatMessage(session.id, {
          role: 'assistant',
          text: `Gagal memindai OCR: ${err.message}`,
          isError: true
        });
      } finally {
        isGenerating = false;
        activeAbortController = null;
        renderAll();
      }
    };

    rootEl.querySelector('[data-chat-act="run-ocr"]')?.addEventListener('click', runOcrOnPendingAttachments);
    rootEl.querySelector('[data-chat-act="run-ocr-smart"]')?.addEventListener('click', runOcrOnPendingAttachments);

    rootEl.querySelectorAll('[data-remove-att]').forEach(btn => {
      btn.onclick = () => {
        pendingAttachments = pendingAttachments.filter(a => a.id !== btn.dataset.removeAtt);
        renderAll();
      };
    });

    rootEl.querySelectorAll('[data-msg-act="apply"]').forEach(btn => {
      btn.onclick = () => applyMessageAction(btn.dataset.msgId, btn.dataset.ws || '');
    });
    rootEl.querySelectorAll('[data-msg-act="retry-comprehensive"]').forEach(btn => {
      btn.onclick = () => {
        const sess = store.getActiveChatSession();
        const msg = (sess?.messages || []).find(m => m.id === btn.dataset.msgId);
        const origInstr = msg?.action?.userInstruction || '';
        const retryPrompt = origInstr
          ? `Ulangi dan terapkan secara MENYELURUH di SEMUA halaman dokumen (termasuk seluruh paragraf, Tiba di, tabel SPPD Poin 1-8, footer SPPD, dan tabel Keterangan Halaman 2-4) menggunakan operasi "replaceAll" dan "setTableCell" yang tepat untuk instruksi berikut: ${origInstr}`
          : 'Pindai ulang SEMUA halaman dokumen secara menyeluruh dan terapkan perubahan yang diminta sebelumnya menggunakan replaceAll dan setTableCell di semua halaman yang relevan.';
        sendUserPrompt(retryPrompt, { forceExecutionMode: 'direct_apply' });
      };
    });
    rootEl.querySelectorAll('[data-msg-act="reject"]').forEach(btn => {
      btn.onclick = () => rejectMessageAction(btn.dataset.msgId);
    });
    rootEl.querySelectorAll('[data-msg-act="copy"]').forEach(btn => {
      btn.onclick = async () => {
        const sess = store.getActiveChatSession();
        const msg = (sess?.messages || []).find(m => m.id === btn.dataset.msgId);
        if (!msg?.text) return;
        try {
          await navigator.clipboard.writeText(msg.text);
          showToast('Teks respons disalin ke clipboard.', 'success');
        } catch {
          showToast('Gagal menyalin ke clipboard.', 'warning');
        }
      };
    });
    rootEl.querySelectorAll('[data-msg-act="toggle-diff"]').forEach(btn => {
      btn.onclick = () => {
        const id = btn.dataset.msgId;
        if (expandedDiffIds.has(id)) expandedDiffIds.delete(id);
        else expandedDiffIds.add(id);
        renderAll();
      };
    });
    rootEl.querySelectorAll('[data-msg-act="undo"]').forEach(btn => {
      btn.onclick = () => undoMessageAction(btn.dataset.msgId);
    });
    rootEl.querySelectorAll('[data-msg-act="open-editor"]').forEach(btn => {
      btn.onclick = () => {
        if (!isFull) return;
        const ws = btn.dataset.ws || 'smart-canvas';
        if (typeof config.onOpenEditorTab === 'function') config.onOpenEditorTab(ws);
        else document.querySelector(`.nav-tab[data-tab="${ws}"]`)?.click();
      };
    });

    const composerInput = rootEl.querySelector('[data-chat-input="1"]');
    const helperEl = rootEl.querySelector('[data-chat-helper="1"]');
    const sendBtnEl = rootEl.querySelector('[data-chat-act="send"]');
    const syncComposerUiState = () => {
      if (!composerInput) return;
      const hasText = composerInput.value.trim().length > 0;
      if (helperEl) {
        helperEl.classList.toggle('hidden', hasText);
      }
      if (sendBtnEl) {
        sendBtnEl.disabled = !hasText && pendingAttachments.length === 0;
      }
    };

    if (composerInput) {
      if (draftPromptText && composerInput.value !== draftPromptText) {
        composerInput.value = draftPromptText;
      }
      composerInput.style.height = 'auto';
      composerInput.style.height = `${Math.min(220, Math.max(24, composerInput.scrollHeight))}px`;
      syncComposerUiState();

      composerInput.addEventListener('input', () => {
        draftPromptText = composerInput.value;
        composerInput.style.height = 'auto';
        composerInput.style.height = `${Math.min(220, Math.max(24, composerInput.scrollHeight))}px`;
        syncComposerUiState();
      });
      composerInput.addEventListener('paste', async (e) => {
        const pastedImages = extractClipboardImageFiles(e.clipboardData);
        if (pastedImages.length > 0) {
          e.preventDefault();
          for (const imgFile of pastedImages.slice(0, 3)) {
            try {
              const att = await readFileAsAttachment(imgFile);
              pendingAttachments.push(att);
            } catch (err) {
              showToast(err.message, 'error');
            }
          }
          showToast(`${Math.min(pastedImages.length, 3)} gambar dari clipboard siap dikirim ke AI.`, 'success');
          renderAll();
          rootEl.querySelector('[data-chat-input="1"]')?.focus();
        }
      });
      composerInput.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if (e.key === 'Escape' && (templatePopoverOpen || vaultFolderPickerOpen)) {
          e.preventDefault();
          templatePopoverOpen = false;
          vaultFolderPickerOpen = false;
          renderAll();
          return;
        }
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          e.stopPropagation();
          sendUserPrompt();
        }
      });
      composerInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          e.stopPropagation();
        }
      });
      composerInput.addEventListener('keyup', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          e.stopPropagation();
        }
      });
    }
    rootEl.querySelector('[data-chat-act="send"]')?.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      sendUserPrompt();
    });
  }

  renderAll();
  return controllerHandle;
}

/**
 * Merender halaman utama tab AI Asisten (Full Workspace 2-Kolom gaya ChatGPT)
 */
export function renderAiChatWorkspace(container, options = {}) {
  if (!container) return null;
  container.innerHTML = '';
  const mountRoot = document.createElement('div');
  mountRoot.className = 'aichat-mount-root';
  mountRoot.style.cssText = 'width:100%;height:100%;min-height:0;display:flex;flex-direction:column;';
  container.appendChild(mountRoot);
  return initChatController(mountRoot, {
    mode: 'full',
    onOpenEditorTab: options.onNavigateTab,
    onOpenVault: () => options.onNavigateTab?.('vault')
  });
}

/**
 * Memasang Panel Percakapan AI Terpadu di dalam Drawer Word Pro / Lembar Kerja
 */
export function mountCompactChatDrawer(drawerEl, options = {}) {
  if (!drawerEl) return null;
  return initChatController(drawerEl, {
    mode: 'drawer',
    ...options
  });
}
