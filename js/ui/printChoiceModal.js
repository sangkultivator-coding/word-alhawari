/**
 * Print & Download Signature Mode Choice Modal + Shared QR Authorization Helpers
 *
 * Enforces:
 * - Barcode QR only appears if the letter is already declared SAH.
 * - On print/PDF or .docx download, user chooses between:
 *   1) Barcode QR Pengesahan (elektronik), OR
 *   2) Kosongan TTD Manual (untuk tanda tangan basah pakai pulpen).
 * - If not yet SAH, offers 1-click "Sahkan & Cetak dengan Barcode QR" (with selectable Kepsek / TU / Kepsek & TU)
 *   or immediate "Kosongan TTD Manual (Pulpen)".
 */

import { store } from '../state.js';
import { showToast } from './notification.js';
import {
  SIGNER_ROLE_OPTIONS,
  applySignatureModeToDocModel,
  buildSignerSelectionInfo,
  buildQrCaptionLines,
  buildVerificationPayload,
  generateQrPngDataUrl,
  registerVerificationInCloud
} from '../letters/verification.js';
import {
  canRevokeOutgoingItem,
  canSignWithRole,
  canSwitchUnits,
  getSelectableSignerRoles,
  resolveDefaultAllowedSignerRole
} from '../auth/permissions.js';
import {
  blobToBase64,
  deleteOutgoingCloud,
  getStoredAuthToken,
  recordOutgoingCloud,
  replaceOutgoingQrCloud,
  updateOutgoingFromEditorCloud
} from '../sync/workspaceClient.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';
import { renderDocModelToVectorPdf } from '../utils/vectorPdfEngine.js';
import { buildDocumentDownloadFilename } from '../letters/smartNaming.js';
import { downloadFile } from '../utils/download.js';
import { renderDocx } from '../docx/render.js';
import {
  computePrintableDimsMm,
  normalizeQrPlacement,
  findPreferredSignatureQrPlacement,
  calibratePlacementFromDom,
  measureQrDomAnchor,
  buildFloatingQrElementHtml
} from './qrFloatingHelper.js';

export function escPrintHtml(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

const ARCHIVE_FORMAT_PREF_KEY = 'ai_docbuilder_outgoing_archive_format_v1';
const QR_SIZE_PREF_KEY = 'ai_docbuilder_outgoing_qr_size_v1';

export function clampOutgoingQrSizePx(val, fallback = 94) {
  const n = Number(val);
  if (!Number.isFinite(n) || n <= 0) return fallback;
  return Math.max(76, Math.min(130, Math.round(n)));
}

export function getSavedOutgoingArchiveFormat(fallback = 'pdf') {
  try {
    if (typeof localStorage !== 'undefined') {
      const saved = localStorage.getItem(ARCHIVE_FORMAT_PREF_KEY);
      if (saved === 'pdf' || saved === 'docx') return saved;
    }
  } catch {}
  return fallback === 'docx' ? 'docx' : 'pdf';
}

export function saveOutgoingArchiveFormatPref(format = 'pdf') {
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(ARCHIVE_FORMAT_PREF_KEY, format === 'docx' ? 'docx' : 'pdf');
    }
  } catch {}
}

export function getSavedOutgoingQrSizePx(fallback = 94) {
  try {
    if (typeof localStorage !== 'undefined') {
      const saved = Number(localStorage.getItem(QR_SIZE_PREF_KEY));
      if (Number.isFinite(saved) && saved >= 76 && saved <= 130) {
        return Math.round(saved);
      }
    }
  } catch {}
  return clampOutgoingQrSizePx(fallback, 94);
}

export function saveOutgoingQrSizePref(sizePx = 94) {
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(QR_SIZE_PREF_KEY, String(clampOutgoingQrSizePx(sizePx, 94)));
    }
  } catch {}
}

export function wireArchiveFormatSelector(rootEl, {
  archiveRadioName = 'out-archive-format',
  downloadPdfCheckboxId = 'chk-out-download-pdf-now',
  qrSizeRadioName = 'out-qr-size'
} = {}) {
  if (!rootEl) return;
  const dlRow = rootEl.querySelector(`[data-archive-dl-for="${archiveRadioName}"]`);
  const radios = [...rootEl.querySelectorAll(`input[name="${archiveRadioName}"]`)];
  const syncRow = () => {
    const selected = radios.find(r => r.checked)?.value || 'pdf';
    if (dlRow) dlRow.style.display = selected === 'pdf' ? 'flex' : 'none';
    saveOutgoingArchiveFormatPref(selected);
  };
  radios.forEach(r => r.addEventListener('change', syncRow));
  syncRow();

  const qrRadios = qrSizeRadioName ? [...rootEl.querySelectorAll(`input[name="${qrSizeRadioName}"]`)] : [];
  qrRadios.forEach(r => r.addEventListener('change', () => {
    if (r.checked) saveOutgoingQrSizePref(r.value);
  }));
  void downloadPdfCheckboxId;
}

export function readArchiveChoiceFromRoot(rootEl, {
  archiveRadioName = 'out-archive-format',
  downloadPdfCheckboxId = 'chk-out-download-pdf-now',
  qrSizeRadioName = 'out-qr-size'
} = {}) {
  if (!rootEl) {
    return {
      archiveFormat: getSavedOutgoingArchiveFormat('pdf'),
      downloadPdfAfterSave: false,
      qrSizePx: getSavedOutgoingQrSizePx(94)
    };
  }
  const selected = rootEl.querySelector(`input[name="${archiveRadioName}"]:checked`)?.value;
  const archiveFormat = selected === 'docx' ? 'docx' : 'pdf';
  const dlChk = downloadPdfCheckboxId ? rootEl.querySelector(`#${downloadPdfCheckboxId}`) : null;
  const qrVal = qrSizeRadioName ? rootEl.querySelector(`input[name="${qrSizeRadioName}"]:checked`)?.value : null;
  return {
    archiveFormat,
    downloadPdfAfterSave: Boolean(archiveFormat === 'pdf' && dlChk?.checked),
    qrSizePx: qrVal ? clampOutgoingQrSizePx(qrVal, 94) : getSavedOutgoingQrSizePx(94)
  };
}

/**
 * Memindai placeholder kurung siku (/\[[^\]]+\]/g) pada isi dokumen / halaman aktif.
 */
export function scanDocumentBracketPlaceholders({
  docModel = null,
  smartPages = null,
  rootEl = null
} = {}) {
  const chunks = [];
  const pushText = (val) => {
    const s = String(val || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    if (s) chunks.push(s);
  };

  if (rootEl && typeof rootEl.querySelectorAll === 'function') {
    const editablePages = rootEl.querySelectorAll('.smart-editable-page, .word-paper-sheet, [contenteditable="true"]');
    if (editablePages.length > 0) {
      editablePages.forEach((el) => pushText(el.innerText || el.textContent || ''));
    } else {
      pushText(rootEl.innerText || rootEl.textContent || '');
    }
  }

  if (chunks.length === 0 && Array.isArray(smartPages) && smartPages.length > 0) {
    smartPages.forEach((p) => pushText(p?.html || p?.text || ''));
  }

  if (chunks.length === 0 && docModel && Array.isArray(docModel.blocks)) {
    for (const b of docModel.blocks) {
      if (!b || typeof b !== 'object') continue;
      pushText(b.title);
      pushText(b.text);
      pushText(b.city);
      pushText(b.date);
      pushText(b.name);
      if (Array.isArray(b.runs)) b.runs.forEach((r) => pushText(r?.text));
      if (Array.isArray(b.rows)) {
        b.rows.forEach((row) => {
          const cells = Array.isArray(row) ? row : (row?.cells || []);
          cells.forEach((cell) => {
            pushText(cell?.text);
            if (Array.isArray(cell?.paragraphs)) {
              cell.paragraphs.forEach((p) => {
                pushText(p?.text);
                if (Array.isArray(p?.runs)) p.runs.forEach((r) => pushText(r?.text));
              });
            }
          });
        });
      }
    }
  }

  const combined = chunks.join(' ');
  const matches = combined.match(/\[[^\]]+\]/g) || [];
  const seen = new Set();
  const items = [];

  for (const raw of matches) {
    const inner = raw.slice(1, -1).replace(/\s+/g, ' ').trim();
    if (!inner || /^\d+$/.test(inner)) continue;
    const key = inner.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    items.push({ raw, label: inner });
  }

  const labels = items.map((it) => it.label);
  let summaryText = '';
  if (labels.length === 1) {
    summaryText = labels[0];
  } else if (labels.length === 2) {
    summaryText = `${labels[0]} dan ${labels[1]}`;
  } else if (labels.length <= 4) {
    summaryText = `${labels.slice(0, -1).join(', ')}, dan ${labels[labels.length - 1]}`;
  } else if (labels.length > 4) {
    summaryText = `${labels.slice(0, 3).join(', ')}, dan ${labels.length - 3} lainnya`;
  }

  const isStudentFocused = labels.some((lbl) => /\b(siswa|murid|nisn|nis|kelas|orang\s*tua|wali|jurusan|nama)\b/i.test(lbl));
  const headingText = items.length > 0
    ? (isStudentFocused ? `${items.length} data siswa belum diisi` : `${items.length} data dokumen belum diisi`)
    : '';

  return {
    count: items.length,
    totalMatches: matches.length,
    items,
    summaryText,
    headingText,
    hasPlaceholders: items.length > 0
  };
}

/**
 * Melompat, menggulir, dan menyorot placeholder [ ... ] pertama di dalam area kanvas yang dapat diedit.
 */
export function jumpToFirstBracketPlaceholder(rootEl, firstRaw = '') {
  if (!rootEl || typeof document === 'undefined' || typeof document.createTreeWalker !== 'function') {
    return false;
  }
  const scopes = [...rootEl.querySelectorAll('.smart-editable-page, [contenteditable="true"]')];
  const targets = scopes.length > 0 ? scopes : [rootEl];
  const re = /\[[^\]]+\]/;

  for (const scope of targets) {
    const walker = document.createTreeWalker(scope, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const txt = node.nodeValue || '';
      const exactIdx = firstRaw ? txt.indexOf(firstRaw) : -1;
      const m = exactIdx !== -1 ? { index: exactIdx, 0: firstRaw } : re.exec(txt);
      if (!m) continue;
      const start = m.index;
      const end = start + m[0].length;
      const editableHost = node.parentElement?.closest?.('[contenteditable="true"]') || scope;
      try {
        node.parentElement?.scrollIntoView?.({ behavior: 'smooth', block: 'center' });
        editableHost?.focus?.({ preventScroll: true });
        const range = document.createRange();
        range.setStart(node, start);
        range.setEnd(node, end);
        const sel = window.getSelection?.();
        if (sel) {
          sel.removeAllRanges();
          sel.addRange(range);
        }
        return true;
      } catch {
        return false;
      }
    }
  }
  return false;
}

/**
 * Membaca pilihan pejabat penandatangan baik dari <select> maupun <input type="radio">.
 */
export function readSelectedSignerRoleFromRoot(rootEl, controlName = 'out-signer-role', fallbackRole = 'kepala_sekolah') {
  if (!rootEl) return { role: fallbackRole, requiresAcc: false };
  const selectEl = rootEl.querySelector(`select[name="${controlName}"]`);
  if (selectEl) {
    const opt = selectEl.selectedOptions?.[0] || selectEl.options?.[selectEl.selectedIndex];
    return {
      role: selectEl.value || fallbackRole,
      requiresAcc: opt?.dataset?.requiresAcc === '1'
    };
  }
  const radioEl = rootEl.querySelector(`input[name="${controlName}"]:checked`);
  return {
    role: radioEl?.value || fallbackRole,
    requiresAcc: radioEl?.dataset?.requiresAcc === '1'
  };
}

/**
 * Mengunci fokus keyboard (focus trap) & shortcut Escape di dalam modal pengesahan.
 */
export function attachAuthorizeModalAccessibility(overlayEl, { onClose = () => {}, onEscape = null, isBusy = () => false } = {}) {
  if (!overlayEl || typeof document === 'undefined') return () => {};
  const previouslyFocused = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  const dialogEl = overlayEl.querySelector('.authorize-modal-wide') || overlayEl;
  dialogEl.setAttribute('role', 'dialog');
  dialogEl.setAttribute('aria-modal', 'true');

  const getFocusable = () => [...dialogEl.querySelectorAll(
    'a[href], button:not([disabled]), input:not([disabled]):not([type="hidden"]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'
  )].filter((el) => {
    const style = window.getComputedStyle ? window.getComputedStyle(el) : null;
    return (!style || (style.display !== 'none' && style.visibility !== 'hidden')) && el.offsetParent !== null;
  });

  const handleKeydown = (e) => {
    if (e.key === 'Escape') {
      e.preventDefault();
      if (isBusy()) return;
      if (typeof onEscape === 'function' && onEscape() === true) return;
      onClose();
      return;
    }
    if (e.key === 'Tab') {
      const list = getFocusable();
      if (list.length === 0) return;
      const first = list[0];
      const last = list[list.length - 1];
      if (e.shiftKey) {
        if (document.activeElement === first || !dialogEl.contains(document.activeElement)) {
          e.preventDefault();
          last.focus();
        }
      } else if (document.activeElement === last || !dialogEl.contains(document.activeElement)) {
        e.preventDefault();
        first.focus();
      }
    }
  };

  document.addEventListener('keydown', handleKeydown, true);
  requestAnimationFrame(() => {
    const list = getFocusable();
    if (list.length > 0 && !dialogEl.contains(document.activeElement)) {
      list[0].focus();
    }
  });

  return () => {
    document.removeEventListener('keydown', handleKeydown, true);
    if (previouslyFocused && document.contains(previouslyFocused)) {
      try { previouslyFocused.focus(); } catch {}
    }
  };
}

/**
 * Shared HTML snippet for Signer Authorization & Outgoing Archive Format Selector inside Catat Surat Keluar modals.
 */
export function buildSignerRoleSelectorHtml({
  radioName = 'out-signer-role',
  checkboxId = 'chk-out-authorize-sah',
  archiveRadioName = 'out-archive-format',
  downloadPdfCheckboxId = 'chk-out-download-pdf-now',
  qrSizeRadioName = 'out-qr-size',
  defaultArchiveFormat = getSavedOutgoingArchiveFormat('pdf'),
  defaultQrSizePx = null,
  defaultRole = 'kepala_sekolah',
  showInlineToggle = true,
  existingVerification = null,
  school = {}
} = {}) {
  const st = store.getState();
  const selectable = getSelectableSignerRoles(st.authUser, st.authPermissions, SIGNER_ROLE_OPTIONS);
  const resolvedDefault = resolveDefaultAllowedSignerRole(st.authUser, st.authPermissions, defaultRole);
  const isDelegated = selectable.some(s => s.id === 'kepala_sekolah' && s.allowed && s.delegated);
  const canRequestAcc = st.authUser?.role === 'tu' && Boolean(getStoredAuthToken());
  const hasLockedKepsekOption = selectable.some(s => !s.allowed);
  const resolvedArchiveFmt = defaultArchiveFormat === 'docx' ? 'docx' : 'pdf';
  const savedQrPx = getSavedOutgoingQrSizePx(94);
  const explicitCanvasPx = Number(defaultQrSizePx);
  const resolvedQrPx = Number.isFinite(explicitCanvasPx) && explicitCanvasPx > 0 && explicitCanvasPx !== 86
    ? clampOutgoingQrSizePx(explicitCanvasPx, savedQrPx)
    : savedQrPx;
  const qrPresetOptions = [
    { px: 76, label: '76 px • Kecil', cmLabel: '2,0 cm' },
    { px: 94, label: '94 px • Pas & Jelas', cmLabel: '2,5 cm' },
    { px: 114, label: '114 px • Besar', cmLabel: '3,0 cm' }
  ];
  const hasCustomQrSize = !qrPresetOptions.some(opt => opt.px === resolvedQrPx);
  if (hasCustomQrSize) {
    const customCm = (resolvedQrPx / 37.8).toFixed(1).replace('.', ',');
    qrPresetOptions.push({ px: resolvedQrPx, label: `${resolvedQrPx} px • Kanvas`, cmLabel: `${customCm} cm` });
  }
  const qrSizeCardsHtml = qrPresetOptions.map(opt => `
    <label class="auth-seg-opt" title="${escPrintHtml(opt.label)}">
      <input type="radio" name="${escPrintHtml(qrSizeRadioName)}" value="${opt.px}" aria-label="${escPrintHtml(opt.label)}" ${opt.px === resolvedQrPx ? 'checked' : ''} />
      <span class="auth-seg-btn">${escPrintHtml(opt.cmLabel)}</span>
    </label>
  `).join('');

  const roleOptionsHtml = selectable.map(opt => {
    const info = buildSignerSelectionInfo(school, opt.id);
    const selected = opt.id === resolvedDefault ? 'selected' : '';
    const allowSelection = opt.allowed || canRequestAcc;
    const disabledAttr = allowSelection ? '' : 'disabled';
    const requiresAccAttr = !opt.allowed && canRequestAcc ? '1' : '0';
    const suffix = !opt.allowed
      ? (canRequestAcc ? ' — Perlu ACC Kepsek' : ' — Perlu izin')
      : (opt.delegated ? ' — Delegasi' : '');
    const displayLabel = `${info.signerName} (${opt.label})${suffix}`;
    return `<option value="${escPrintHtml(opt.id)}" data-requires-acc="${requiresAccAttr}" ${selected} ${disabledAttr}>${escPrintHtml(displayLabel)}</option>`;
  }).join('');

  const hasUnlockedCanvasQr = Boolean(
    existingVerification?.isVerifiedSah
    && existingVerification?.qrDataUrl
    && !existingVerification?.outgoingId
  );
  const hasLockedOutgoingQr = Boolean(
    existingVerification?.isVerifiedSah
    && existingVerification?.outgoingId
  );

  const topHeaderHtml = showInlineToggle
    ? `
      <label class="authorize-toggle-row">
        <input type="checkbox" id="${escPrintHtml(checkboxId)}" checked />
        <div>
          <strong>Nyatakan sah dan terbitkan Barcode QR</strong>
          <small>QR aktif setelah pengesahan${isDelegated ? ' (delegasi TU aktif)' : ''}.${canRequestAcc && hasLockedKepsekOption ? ' Pilihan Kepala Sekolah otomatis masuk antrean ACC.' : ''}</small>
        </div>
      </label>
    `
    : `
      <div class="authorize-status-strip sr-only" role="status">
        ${
          hasUnlockedCanvasQr
            ? `Barcode QR SAH Sudah Aktif di Kanvas — ${escPrintHtml(existingVerification.verificationId || '-')}`
            : hasLockedOutgoingQr
            ? `Dokumen Sudah Tercatat di Surat Keluar — ${escPrintHtml(existingVerification.nomorSurat || '')}`
            : 'Status draf siap disahkan'
        }
      </div>
    `;

  return `
    <div class="authorize-box">
      ${topHeaderHtml}
      <div class="auth-ctrl-group">
        <label class="auth-ctrl-label" for="${escPrintHtml(radioName)}-select">Penandatangan</label>
        <select id="${escPrintHtml(radioName)}-select" class="auth-select" name="${escPrintHtml(radioName)}" data-signer-role-select="true">
          ${roleOptionsHtml}
        </select>
      </div>
      <div class="auth-ctrl-group">
        <span class="auth-ctrl-label">Format arsip</span>
        <div class="auth-segmented" role="radiogroup" aria-label="Format arsip">
          <label class="auth-seg-opt" title="Bekukan menjadi berkas PDF 1:1 permanen">
            <input type="radio" name="${escPrintHtml(archiveRadioName)}" value="pdf" ${resolvedArchiveFmt === 'pdf' ? 'checked' : ''} />
            <span class="auth-seg-btn">PDF terkunci</span>
          </label>
          <label class="auth-seg-opt" title="Simpan sebagai dokumen Word (.docx)">
            <input type="radio" name="${escPrintHtml(archiveRadioName)}" value="docx" ${resolvedArchiveFmt === 'docx' ? 'checked' : ''} />
            <span class="auth-seg-btn">Word (.docx)</span>
          </label>
        </div>
        <label class="archive-format-dl-row" data-archive-dl-for="${escPrintHtml(archiveRadioName)}" style="display:${resolvedArchiveFmt === 'pdf' ? 'flex' : 'none'};">
          <input type="checkbox" id="${escPrintHtml(downloadPdfCheckboxId)}" />
          <span>Unduh PDF otomatis setelah disimpan</span>
        </label>
      </div>
      <div class="auth-ctrl-group">
        <span class="auth-ctrl-label">Ukuran QR</span>
        <div class="auth-segmented qr-size-choice-grid ${hasCustomQrSize ? 'has-custom' : ''}" role="radiogroup" aria-label="Ukuran QR">
          ${qrSizeCardsHtml}
        </div>
        <p class="auth-ctrl-hint">2,5 cm disarankan. Terkunci setelah disimpan.</p>
      </div>
    </div>
  `;
}

/**
 * Modal overlay progres pengesahan 1% - 100% agar proses SAH / QR / TTD terasa jelas dan transparan.
 */
export function createSahkanProgressController({
  title = 'Memproses Pengesahan Surat',
  subtitle = 'Mohon tunggu hingga pengesahan selesai 100%',
  completeTitle = 'Pengesahan Selesai (100%)',
  failTitle = 'Pengesahan Gagal',
  steps = [
    'Validasi otorisasi & persiapan dokumen',
    'Membuat Barcode QR / data pengesahan',
    'Sinkronisasi server verifikasi SAH',
    'Finalisasi dokumen'
  ]
} = {}) {
  if (typeof document === 'undefined' || !document.body) {
    return {
      update() {},
      async complete() {},
      async fail() {},
      close() {}
    };
  }

  document.getElementById('modal-sahkan-progress')?.remove();

  const stepList = Array.isArray(steps) && steps.length > 0 ? steps : ['Memproses pengesahan'];
  const overlay = document.createElement('div');
  overlay.id = 'modal-sahkan-progress';
  overlay.className = 'modal-overlay sahkan-progress-overlay';
  overlay.innerHTML = `
    <div class="modal-card sahkan-progress-card" role="dialog" aria-modal="true" aria-live="polite">
      <div class="sahkan-prog-head">
        <div class="sahkan-prog-emblem" id="sahkan-prog-emblem">
          <span class="sahkan-prog-spinner" aria-hidden="true"></span>
        </div>
        <div class="sahkan-prog-titles">
          <h3 id="sahkan-prog-title">${escPrintHtml(title)}</h3>
          <p id="sahkan-prog-subtitle">${escPrintHtml(subtitle)}</p>
        </div>
        <div class="sahkan-prog-pct" id="sahkan-prog-pct">1%</div>
      </div>

      <div class="sahkan-prog-track" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="1" id="sahkan-prog-track">
        <div class="sahkan-prog-fill" id="sahkan-prog-fill" style="width: 1%;"></div>
      </div>

      <div class="sahkan-prog-status" id="sahkan-prog-status">${escPrintHtml(stepList[0])}</div>

      <ul class="sahkan-prog-steps" id="sahkan-prog-steps">
        ${stepList.map((label, idx) => `
          <li class="sahkan-prog-step ${idx === 0 ? 'is-active' : ''}" data-step-idx="${idx}">
            <span class="sahkan-step-dot">${idx === 0 ? '⏳' : '•'}</span>
            <span class="sahkan-step-text">${escPrintHtml(label)}</span>
          </li>
        `).join('')}
      </ul>

      <div class="sahkan-prog-footer hidden" id="sahkan-prog-footer">
        <button type="button" id="btn-sahkan-progress-close" class="btn btn-secondary" style="min-width:110px;">Tutup</button>
      </div>
    </div>
  `;

  document.body.appendChild(overlay);

  const pctEl = overlay.querySelector('#sahkan-prog-pct');
  const fillEl = overlay.querySelector('#sahkan-prog-fill');
  const trackEl = overlay.querySelector('#sahkan-prog-track');
  const statusEl = overlay.querySelector('#sahkan-prog-status');
  const emblemEl = overlay.querySelector('#sahkan-prog-emblem');
  const titleEl = overlay.querySelector('#sahkan-prog-title');
  const footerEl = overlay.querySelector('#sahkan-prog-footer');
  const closeBtn = overlay.querySelector('#btn-sahkan-progress-close');
  const stepEls = Array.from(overlay.querySelectorAll('.sahkan-prog-step'));

  let currentPct = 1;
  const setStepsState = (activeIdx, allDone = false, hasError = false) => {
    stepEls.forEach((el, idx) => {
      el.classList.remove('is-active', 'is-done', 'is-error');
      const dot = el.querySelector('.sahkan-step-dot');
      if (allDone || idx < activeIdx) {
        el.classList.add('is-done');
        if (dot) dot.textContent = '✓';
      } else if (idx === activeIdx) {
        el.classList.add(hasError ? 'is-error' : 'is-active');
        if (dot) dot.textContent = hasError ? '✕' : '⏳';
      } else {
        if (dot) dot.textContent = '•';
      }
    });
  };

  const update = (percent, statusText = '', activeStepIdx = null) => {
    const clamped = Math.max(1, Math.min(100, Math.round(Number(percent) || currentPct)));
    currentPct = Math.max(currentPct, clamped);
    if (pctEl) pctEl.textContent = `${currentPct}%`;
    if (fillEl) fillEl.style.width = `${currentPct}%`;
    if (trackEl) trackEl.setAttribute('aria-valuenow', String(currentPct));
    if (statusText && statusEl) statusEl.textContent = statusText;
    if (Number.isInteger(activeStepIdx)) {
      setStepsState(activeStepIdx, false, false);
    }
  };

  const close = () => {
    overlay.remove();
  };

  const complete = async (doneMessage = 'Pengesahan berhasil! Dokumen dinyatakan SAH.') => {
    currentPct = 100;
    if (pctEl) pctEl.textContent = '100%';
    if (fillEl) {
      fillEl.style.width = '100%';
      fillEl.classList.add('is-complete');
    }
    if (trackEl) trackEl.setAttribute('aria-valuenow', '100');
    if (statusEl) statusEl.textContent = doneMessage;
    if (titleEl) titleEl.textContent = completeTitle || 'Selesai (100%)';
    if (emblemEl) {
      emblemEl.classList.add('is-done');
      emblemEl.innerHTML = '<span>✓</span>';
    }
    setStepsState(stepEls.length, true, false);
    await new Promise(resolve => setTimeout(resolve, 550));
    close();
  };

  const fail = async (errorMessage = 'Proses gagal diproses.', activeStepIdx = null) => {
    if (titleEl) titleEl.textContent = failTitle || 'Proses Gagal';
    if (statusEl) {
      statusEl.textContent = errorMessage;
      statusEl.classList.add('is-error');
    }
    if (fillEl) fillEl.classList.add('is-error');
    if (emblemEl) {
      emblemEl.classList.add('is-error');
      emblemEl.innerHTML = '<span>!</span>';
    }
    const errIdx = Number.isInteger(activeStepIdx)
      ? activeStepIdx
      : Math.max(0, Math.min(stepEls.length - 1, Math.floor((currentPct / 100) * stepEls.length)));
    setStepsState(errIdx, false, true);
    if (footerEl) footerEl.classList.remove('hidden');
    await new Promise((resolve) => {
      if (closeBtn) {
        closeBtn.onclick = () => {
          close();
          resolve();
        };
      } else {
        setTimeout(() => {
          close();
          resolve();
        }, 1600);
      }
    });
  };

  return { update, complete, fail, close };
}

/**
 * Memeriksa kelengkapan dokumen sebelum pengesahan SAH / pengajuan ACC (Pre-Flight Check).
 * Mendeteksi placeholder template tertinggal (_______ / ....... / {{...}}), nomor surat kosong/'-',
 * penandatangan kosong, dan ketidaksesuaian unit Kop (SMK vs SMP) dengan isi surat.
 */
export function runDocumentPreFlightCheck({
  entryBase = null,
  docModel = null,
  school = null
} = {}) {
  const findings = [];
  const doc = docModel || entryBase?.document || {};
  const effectiveSchool = school || doc?.letterData?.schoolProfile || {};

  const parts = [];
  const pushTxt = (val) => {
    const s = String(val || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    if (s) parts.push(s);
  };

  pushTxt(entryBase?.title);
  pushTxt(entryBase?.perihal);
  pushTxt(entryBase?.recipientName);

  for (const b of Array.isArray(doc?.blocks) ? doc.blocks : []) {
    if (!b || typeof b !== 'object') continue;
    pushTxt(b.title);
    pushTxt(b.text);
    pushTxt(b.city);
    pushTxt(b.date);
    pushTxt(b.name);
    if (Array.isArray(b.runs)) {
      b.runs.forEach(r => pushTxt(r?.text));
    }
    if (Array.isArray(b.rows)) {
      b.rows.forEach((row) => {
        const cells = Array.isArray(row) ? row : (row?.cells || []);
        cells.forEach((cell) => {
          pushTxt(cell?.text);
          if (Array.isArray(cell?.paragraphs)) {
            cell.paragraphs.forEach(p => {
              pushTxt(p?.text);
              if (Array.isArray(p?.runs)) p.runs.forEach(r => pushTxt(r?.text));
            });
          }
        });
      });
    }
  }

  if (Array.isArray(entryBase?.smartPagesSnapshot?.pages)) {
    entryBase.smartPagesSnapshot.pages.forEach(p => pushTxt(p?.html));
  }

  const fullText = parts.join(' ').replace(/\s+/g, ' ').trim();
  const nomorRaw = String(entryBase?.nomorSurat || doc?.letterData?.formData?.nomorSurat || '').trim();

  // 1. Cek Nomor Surat masih kosong / placeholder / '-'
  if (!nomorRaw || nomorRaw === '-' || /^0{3,}\b/.test(nomorRaw) || /_{3,}|\.{4,}|XXXX/i.test(nomorRaw)) {
    findings.push({
      code: 'missing_nomor',
      severity: 'warning',
      title: 'Nomor Surat Belum Lengkap',
      detail: `Nomor surat saat ini tercatat "${nomorRaw || '(kosong)'}". Pastikan nomor urut surat resmi sudah terisi sebelum disahkan.`
    });
  }

  // 2. Cek placeholder template tertinggal
  const placeholderHits = [];
  if (/_{3,}/.test(fullText)) placeholderHits.push('garis kosong "_______"');
  if (/\.{4,}/.test(fullText)) placeholderHits.push('titik isian "......."');
  const bracketMatches = fullText.match(/\[(?:isi|nama|tanggal|nomor|alamat|tempat|judul|jabatan|nip)[^\]]*\]|<\/?(?:isi|nama|tanggal|nomor)[^>]*>|\{\{[^}]+\}\}/gi);
  if (bracketMatches?.length) {
    placeholderHits.push(`tag isian (${bracketMatches.slice(0, 2).join(', ')})`);
  }
  if (placeholderHits.length > 0) {
    findings.push({
      code: 'template_placeholder',
      severity: 'warning',
      title: 'Teks Template Belum Diisi',
      detail: `Ditemukan sisa templat di dalam dokumen: ${placeholderHits.join('; ')}.`
    });
  }

  // 3. Cek kecocokan Kop / Unit Sekolah vs isi surat (SMK vs SMP)
  const kopUnitRaw = String(effectiveSchool?.unitId || doc?.targetUnitId || '').toLowerCase();
  const kopNameRaw = String(effectiveSchool?.schoolName || '').toLowerCase();
  const isSmkKop = kopUnitRaw === 'smk' || (kopNameRaw.includes('smk') && !kopNameRaw.includes('smp'));
  const isSmpKop = kopUnitRaw === 'smp' || (kopNameRaw.includes('smp') && !kopNameRaw.includes('smk'));
  const hasExplicitSmpBody = /\bsmp\s+it\s+al[\s-]*hawari\b|\bsmp\s+al[\s-]*hawari\b/i.test(fullText);
  const hasExplicitSmkBody = /\bsmk\s+it\s+al[\s-]*hawari\b|\bsmk\s+al[\s-]*hawari\b/i.test(fullText);

  if (isSmkKop && hasExplicitSmpBody && !hasExplicitSmkBody) {
    findings.push({
      code: 'unit_kop_mismatch',
      severity: 'warning',
      title: 'Kop SMK Berbeda Dengan Isi Surat (SMP)',
      detail: 'Kop/unit aktif saat ini SMK, tetapi isi surat menyebut SMP IT Al-Hawari. Pertimbangkan mengganti Kop/Unit ke SMP.'
    });
  } else if (isSmpKop && hasExplicitSmkBody && !hasExplicitSmpBody) {
    findings.push({
      code: 'unit_kop_mismatch',
      severity: 'warning',
      title: 'Kop SMP Berbeda Dengan Isi Surat (SMK)',
      detail: 'Kop/unit aktif saat ini SMP, tetapi isi surat menyebut SMK IT Al-Hawari. Pertimbangkan mengganti Kop/Unit ke SMK.'
    });
  }

  // 4. Cek penerima masih "Umum" / "-" jika bukan pengumuman
  const recRaw = String(entryBase?.recipientName || '').trim();
  if (recRaw && (/^-{1,}$/.test(recRaw) || /_{3,}|\.{4,}/.test(recRaw))) {
    findings.push({
      code: 'recipient_placeholder',
      severity: 'warning',
      title: 'Nama Penerima Belum Diisi',
      detail: `Kolom penerima masih "${recRaw}".`
    });
  }

  return {
    ok: findings.length === 0,
    findings
  };
}

/**
 * Menampilkan dialog Pre-Flight Check interaktif (non-blocking warning: bisa perbaiki atau tetap sahkan).
 */
export function confirmPreFlightModal({
  findings = [],
  actionLabel = 'Sahkan Dokumen'
} = {}) {
  if (!Array.isArray(findings) || findings.length === 0 || typeof document === 'undefined') {
    return Promise.resolve(true);
  }

  document.getElementById('modal-preflight-check')?.remove();

  return new Promise((resolve) => {
    const overlay = document.createElement('div');
    overlay.id = 'modal-preflight-check';
    overlay.className = 'modal-overlay';
    overlay.style.zIndex = '10090';
    overlay.innerHTML = `
      <div class="modal-card" style="max-width: 520px; width: calc(100% - 24px); border-top: 4px solid #f59e0b;">
        <div class="modal-header" style="display:flex;align-items:center;justify-content:space-between;border-bottom:1px solid #e2e8f0;padding-bottom:10px;margin-bottom:12px;">
          <div style="display:flex;align-items:center;gap:8px;">
            <span style="font-size:20px;">⚠️</span>
            <div>
              <h3 style="margin:0;font-size:15.5px;color:#0f172a;">Pemeriksaan Kelengkapan Surat (Pre-Flight Check)</h3>
              <p style="margin:2px 0 0;font-size:11.5px;color:#64748b;">Ditemukan ${findings.length} catatan sebelum menjalankan <strong>${escPrintHtml(actionLabel)}</strong>.</p>
            </div>
          </div>
          <button type="button" id="btn-preflight-close" class="btn-icon-ghost" aria-label="Tutup">✕</button>
        </div>
        <div style="display:grid;gap:8px;max-height:52vh;overflow-y:auto;padding-right:2px;">
          ${findings.map(f => `
            <div style="background:#fffbeb;border:1px solid #fde68a;border-radius:8px;padding:10px 12px;">
              <div style="font-size:12.5px;font-weight:700;color:#92400e;">• ${escPrintHtml(f.title)}</div>
              <div style="font-size:12px;color:#78350f;margin-top:3px;line-height:1.45;">${escPrintHtml(f.detail)}</div>
            </div>
          `).join('')}
        </div>
        <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:14px;border-top:1px solid #e2e8f0;padding-top:12px;">
          <button type="button" id="btn-preflight-fix" class="btn btn-primary" style="font-weight:600;">✏️ Perbaiki Dulu</button>
          <button type="button" id="btn-preflight-proceed" class="btn btn-secondary" style="border:1px solid #cbd5e1;">Lanjutkan ${escPrintHtml(actionLabel)} Tetap</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);

    const finish = (proceed) => {
      window.removeEventListener('keydown', onKeyDown);
      overlay.remove();
      resolve(Boolean(proceed));
    };
    const onKeyDown = (e) => {
      if (e.key === 'Escape') finish(false);
    };
    window.addEventListener('keydown', onKeyDown);
    overlay.querySelector('#btn-preflight-close').onclick = () => finish(false);
    overlay.querySelector('#btn-preflight-fix').onclick = () => finish(false);
    overlay.querySelector('#btn-preflight-proceed').onclick = () => finish(true);
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) finish(false);
    });
  });
}

export async function buildFrozenOutgoingVectorPdf({
  docModel,
  qrDataUrl = '',
  qrPlacement = null,
  pageSheetEls = null,
  signerRole = 'kepala_sekolah',
  signerName = '',
  school = null,
  entryBase = null,
  letterOptions = null
} = {}) {
  if (!docModel || !Array.isArray(docModel.blocks) || docModel.blocks.length === 0) {
    return null;
  }
  const opts = letterOptions || (typeof store?.getLetterOptions === 'function' ? store.getLetterOptions() : {}) || {};
  const calibratedPlacement = resolveEffectiveVectorQrPlacement({
    mode: qrDataUrl ? 'qr' : 'manual',
    qrDataUrl,
    qrPlacement: qrPlacement || docModel.qrPlacement || entryBase?.qrPlacement || null,
    docModel,
    pageSheetEls,
    school,
    preserveExplicitSize: true
  });
  const res = await renderDocModelToVectorPdf(docModel, {
    outputType: 'blob',
    paperSize: docModel.paperSize || docModel?.pageSetup?.paperSize || opts.paperSize || 'a4',
    orientation: docModel.orientation || docModel?.pageSetup?.orientation || opts.orientation || 'portrait',
    margins: docModel.customMargins || docModel?.pageSetup?.margins || opts.margins,
    fontFamily: docModel.fontFamily || opts.fontFamily,
    fontSize: docModel.fontSize || opts.fontSize,
    lineHeight: docModel.lineSpacing || opts.lineSpacing || opts.lineHeight,
    pageNumberPosition: docModel.pageNumberPosition || (opts.pageNumbering?.enabled ? (opts.pageNumbering.position || 'bottom-center') : opts.pageNumberPosition),
    headerFooter: docModel.headerFooter || opts.headerFooter,
    watermark: docModel.watermark || opts.watermark,
    qrDataUrl,
    qrPlacement: calibratedPlacement,
    signatureMode: qrDataUrl ? 'qr' : 'manual',
    signerRole,
    signerName,
    schoolProfile: school
  });
  const pdfBlob = res?.data;
  if (!pdfBlob) return null;
  const pdfBase64 = await blobToBase64(pdfBlob);
  const fileName = buildDocumentDownloadFilename({
    kind: 'outgoing',
    sequenceNumber: entryBase?.sequenceNumber || 0,
    typeCode: entryBase?.typeCode || '',
    title: entryBase?.title || docModel?.meta?.title || 'SURAT_DINAS',
    perihal: entryBase?.perihal || '',
    recipientName: entryBase?.recipientName || '',
    tanggalSurat: entryBase?.tanggalSurat || '',
    unitId: school?.unitId,
    schoolProfile: school
  }).replace(/\.docx$/i, '.pdf');
  return {
    pdfBlob,
    pdfBase64,
    calibratedPlacement,
    archivedPdfMeta: {
      fileName,
      pageCount: Number(res.pageCount) || 1,
      sizeBytes: Number(res.sizeBytes || pdfBlob.size) || 0
    }
  };
}

/**
 * Unified helper to declare SAH, generate Barcode QR PNG, optionally freeze 1:1 Vector PDF,
 * sync to Netlify Cloud + Google Drive, and record/lock the entry in Buku Surat Keluar.
 */
export async function authorizeAndRecordOutgoing({
  entryBase,
  school,
  signerRole = 'kepala_sekolah',
  authorizeSah = true,
  archiveFormat = 'docx', // 'pdf' | 'docx'
  downloadPdfAfterSave = false,
  pageSheetEls = null,
  preferredQrSizePx = null,
  existingVerification = null,
  syncActiveDocMode = '', // 'standard' | 'smart' | ''
  clearAfterSave = false,
  skipPreFlightCheck = false
} = {}) {
  const st = store.getState();
  const effectiveSchool = school || store.getEffectiveSchoolForDocument(entryBase?.document) || st.schoolProfile || {};
  const cloudUnitOverride = canSwitchUnits(st.authUser) ? (effectiveSchool?.unitId || '') : '';
  const effectiveRole = signerRole || resolveDefaultAllowedSignerRole(st.authUser, st.authPermissions);
  const resolvedArchiveFormat = archiveFormat === 'pdf' ? 'pdf' : 'docx';

  if (authorizeSah && !skipPreFlightCheck && typeof document !== 'undefined') {
    const preFlight = runDocumentPreFlightCheck({
      entryBase,
      docModel: entryBase?.document || null,
      school: effectiveSchool
    });
    if (!preFlight.ok) {
      const proceed = await confirmPreFlightModal({
        findings: preFlight.findings,
        actionLabel: 'Sahkan Surat'
      });
      if (!proceed) {
        const cancelErr = new Error('Pengesahan ditunda agar Anda dapat melengkapi dokumen terlebih dahulu.');
        cancelErr.isPreFlightCancelled = true;
        throw cancelErr;
      }
    }
  }

  const progress = (authorizeSah && typeof document !== 'undefined')
    ? createSahkanProgressController({
        title: 'Mengesahkan Surat Resmi',
        subtitle: `${entryBase?.title || 'Surat Dinas'} • Pejabat: ${effectiveRole === 'tata_usaha' ? 'Tata Usaha' : 'Kepala Sekolah'}`,
        steps: [
          'Validasi otorisasi & nomor urut',
          'Membuat Barcode QR pengesahan',
          resolvedArchiveFormat === 'pdf' ? 'Membekukan surat menjadi PDF 1:1 Anti-Rusak' : 'Menyiapkan berkas & arsip Word (.docx)',
          'Mendaftarkan pengesahan SAH ke server cloud'
        ]
      })
    : null;

  if (authorizeSah) {
    progress?.update(12, 'Memeriksa hak otorisasi pejabat penandatangan...', 0);
    const roleCheck = canSignWithRole(st.authUser, st.authPermissions, effectiveRole);
    if (!roleCheck.allowed) {
      await progress?.fail(roleCheck.reason || 'Anda tidak memiliki izin pengesahan untuk pejabat ini.', 0);
      showToast(roleCheck.reason || 'Anda tidak memiliki izin pengesahan untuk pejabat ini.', 'error');
      throw new Error(roleCheck.reason || 'Akses pengesahan ditolak.');
    }
  }

  const signerInfo = buildSignerSelectionInfo(effectiveSchool, effectiveRole);
  const authToken = getStoredAuthToken();

  let docxBase64 = '';
  let pdfBundle = null;
  const workingEntryBase = { ...entryBase };

  if (!authorizeSah && resolvedArchiveFormat === 'pdf' && workingEntryBase?.document && typeof window !== 'undefined') {
    try {
      pdfBundle = await buildFrozenOutgoingVectorPdf({
        docModel: workingEntryBase.document,
        qrDataUrl: '',
        pageSheetEls,
        signerRole: effectiveRole,
        signerName: workingEntryBase.signerName || signerInfo.signerName,
        school: effectiveSchool,
        entryBase: workingEntryBase
      });
    } catch {}
  } else if (authToken && !authorizeSah && workingEntryBase?.document && typeof window !== 'undefined') {
    try {
      const manualDoc = applySignatureModeToDocModel(workingEntryBase.document, { mode: 'manual' });
      const blob = await renderDocx(manualDoc, 'blob');
      docxBase64 = await blobToBase64(blob);
    } catch {}
  }

  if (!authorizeSah) {
    const draftEntry = {
      ...workingEntryBase,
      signerRole: signerInfo.signerRole,
      signerTitle: signerInfo.signerTitle,
      signerName: workingEntryBase.signerName || signerInfo.signerName,
      signerNip: signerInfo.signerNip,
      signerRank: signerInfo.signerRank,
      isVerifiedSah: false,
      verificationStatus: 'unverified',
      archiveFormat: resolvedArchiveFormat,
      hasArchivedPdf: Boolean(pdfBundle?.pdfBase64),
      ...(pdfBundle?.archivedPdfMeta ? {
        archivedPdfFileName: pdfBundle.archivedPdfMeta.fileName,
        archivedPdfPageCount: pdfBundle.archivedPdfMeta.pageCount,
        archivedPdfSizeBytes: pdfBundle.archivedPdfMeta.sizeBytes
      } : {})
    };

    if (authToken) {
      const cloudSave = await recordOutgoingCloud({
        authorizeSah: false,
        signerRole: effectiveRole,
        archiveFormat: resolvedArchiveFormat,
        docxBase64,
        ...(pdfBundle?.pdfBase64 ? {
          pdfBase64: pdfBundle.pdfBase64,
          archivedPdfMeta: pdfBundle.archivedPdfMeta
        } : {}),
        entry: {
          ...draftEntry,
          documentSnapshot: workingEntryBase.document || null
        }
      }, cloudUnitOverride);
      if (cloudSave.ok && cloudSave.item) {
        const recorded = store.upsertOutgoingLetterFromCloud(cloudSave.item);
        if (pdfBundle?.pdfBase64 && recorded?.id) {
          store.saveOutgoingPdfCache(recorded.id, { pdfBase64: pdfBundle.pdfBase64, ...pdfBundle.archivedPdfMeta });
        }
        if (downloadPdfAfterSave && pdfBundle?.pdfBlob) {
          downloadFile(pdfBundle.pdfBlob, pdfBundle.archivedPdfMeta.fileName, 'application/pdf');
        }
        if (!clearAfterSave && syncActiveDocMode) {
          store.setActiveDocumentVerification(null, syncActiveDocMode);
        } else if (clearAfterSave) {
          store.syncActiveDocumentNumberToNextOutgoing(true);
        }
        return { recorded, qrDataUrl: '', payload: null, pdfBlob: pdfBundle?.pdfBlob || null, cloudResult: cloudSave };
      }
    }

    const recorded = store.addOutgoingLetter({
      ...draftEntry,
      cloudSynced: false,
      skipAutoAdvanceNumber: !clearAfterSave
    });
    if (pdfBundle?.pdfBase64 && recorded?.id) {
      store.saveOutgoingPdfCache(recorded.id, { pdfBase64: pdfBundle.pdfBase64, ...pdfBundle.archivedPdfMeta });
    }
    if (downloadPdfAfterSave && pdfBundle?.pdfBlob) {
      downloadFile(pdfBundle.pdfBlob, pdfBundle.archivedPdfMeta.fileName, 'application/pdf');
    }
    if (!clearAfterSave && syncActiveDocMode) {
      store.setActiveDocumentVerification(null, syncActiveDocMode);
    }
    return { recorded, qrDataUrl: '', payload: null, pdfBlob: pdfBundle?.pdfBlob || null, cloudResult: { ok: false, skipped: true } };
  }

  const activeExistingVer = existingVerification
    || (entryBase?.document?.verification?.isVerifiedSah ? entryBase.document.verification : null);
  const canReuseCanvasQr = Boolean(
    activeExistingVer?.isVerifiedSah
    && activeExistingVer?.verificationId
    && activeExistingVer?.qrDataUrl
    && !activeExistingVer?.outgoingId
    && (!activeExistingVer?.signerRole || activeExistingVer.signerRole === effectiveRole)
  );

  progress?.update(
    35,
    canReuseCanvasQr ? 'Mengunci Barcode QR aktif dari kanvas...' : 'Menerbitkan Barcode QR verifikasi surat...',
    1
  );
  const payload = buildVerificationPayload({
    entry: workingEntryBase,
    school: effectiveSchool,
    signerRole: effectiveRole
  });
  if (canReuseCanvasQr) {
    payload.verificationId = activeExistingVer.verificationId;
    payload.verificationUrl = activeExistingVer.verificationUrl || payload.verificationUrl;
    payload.manageToken = activeExistingVer.manageToken || payload.manageToken;
  }
  const qrDataUrl = canReuseCanvasQr && activeExistingVer.qrDataUrl
    ? activeExistingVer.qrDataUrl
    : generateQrPngDataUrl(payload.verificationUrl);

  progress?.update(
    60,
    resolvedArchiveFormat === 'pdf'
      ? 'Membekukan tata letak & Barcode QR menjadi file PDF 1:1...'
      : 'Menyusun paket dokumen Word & barcode...',
    2
  );
  if (workingEntryBase?.document && typeof window !== 'undefined') {
    const desiredQrSizePx = Number.isFinite(Number(preferredQrSizePx)) && Number(preferredQrSizePx) > 0
      ? clampOutgoingQrSizePx(preferredQrSizePx, 94)
      : clampOutgoingQrSizePx(workingEntryBase.qrPlacement?.sizePx || getSavedOutgoingQrSizePx(94), 94);
    const pageCountHint = Math.max(1, Array.isArray(pageSheetEls) ? pageSheetEls.filter(Boolean).length : 1);
    const rawQrSeed = workingEntryBase.qrPlacement || workingEntryBase.document?.qrPlacement || null;
    const seededPlacement = rawQrSeed
      ? normalizeQrPlacement({ ...rawQrSeed, sizePx: desiredQrSizePx }, pageCountHint)
      : normalizeQrPlacement({
          ...findPreferredSignatureQrPlacement(workingEntryBase.document, pageCountHint, effectiveSchool),
          sizePx: desiredQrSizePx
        }, pageCountHint);
    const lockedPlacement = resolveEffectiveVectorQrPlacement({
      mode: 'qr',
      qrDataUrl,
      qrPlacement: seededPlacement,
      docModel: workingEntryBase.document,
      pageSheetEls,
      school: effectiveSchool,
      preserveExplicitSize: true
    });
    if (lockedPlacement) {
      workingEntryBase.qrPlacement = lockedPlacement;
      workingEntryBase.document = { ...workingEntryBase.document, qrPlacement: lockedPlacement };
    }

    if (resolvedArchiveFormat === 'pdf') {
      try {
        pdfBundle = await buildFrozenOutgoingVectorPdf({
          docModel: workingEntryBase.document,
          qrDataUrl,
          qrPlacement: workingEntryBase.qrPlacement || null,
          pageSheetEls,
          signerRole: effectiveRole,
          signerName: payload.signerName,
          school: effectiveSchool,
          entryBase: workingEntryBase
        });
        if (pdfBundle?.calibratedPlacement) {
          workingEntryBase.qrPlacement = pdfBundle.calibratedPlacement;
          workingEntryBase.document = { ...workingEntryBase.document, qrPlacement: pdfBundle.calibratedPlacement };
        }
      } catch (pdfErr) {
        console.warn('[PDF Archive] Gagal membekukan PDF saat pengesahan:', pdfErr);
      }
    }
    if (authToken && (!pdfBundle || resolvedArchiveFormat !== 'pdf')) {
      try {
        const qrDocForDrive = applySignatureModeToDocModel(workingEntryBase.document, {
          mode: 'qr',
          qrDataUrl,
          verificationUrl: payload.verificationUrl,
          signerRole: effectiveRole,
          signerInfo,
          school: effectiveSchool,
          syncSignerFields: false
        });
        const qrBlob = await renderDocx(qrDocForDrive, 'blob');
        docxBase64 = await blobToBase64(qrBlob);
      } catch {}
    }
  }

  progress?.update(82, 'Mendaftarkan pengesahan SAH ke server cloud...', 3);
  if (authToken) {
    const cloudSave = await recordOutgoingCloud({
      authorizeSah: true,
      signerRole: effectiveRole,
      archiveFormat: resolvedArchiveFormat,
      docxBase64,
      ...(pdfBundle?.pdfBase64 ? {
        pdfBase64: pdfBundle.pdfBase64,
        archivedPdfMeta: pdfBundle.archivedPdfMeta
      } : {}),
      entry: {
        ...workingEntryBase,
        archiveFormat: resolvedArchiveFormat,
        hasArchivedPdf: Boolean(pdfBundle?.pdfBase64),
        ...(pdfBundle?.archivedPdfMeta ? {
          archivedPdfFileName: pdfBundle.archivedPdfMeta.fileName,
          archivedPdfPageCount: pdfBundle.archivedPdfMeta.pageCount,
          archivedPdfSizeBytes: pdfBundle.archivedPdfMeta.sizeBytes
        } : {}),
        signerRole: payload.signerRole,
        signerTitle: payload.signerTitle,
        signerName: payload.signerName,
        signerNip: payload.signerNip,
        signerRank: payload.signerRank,
        verificationId: payload.verificationId,
        verificationUrl: payload.verificationUrl,
        qrDataUrl,
        manageToken: payload.manageToken,
        verificationStatement: payload.verificationStatement,
        verificationDetails: payload.details,
        isVerifiedSah: true,
        verificationStatus: 'sah',
        documentSnapshot: workingEntryBase.document || null
      },
      verificationPayload: payload
    }, cloudUnitOverride);

    if (cloudSave.forbidden) {
      await progress?.fail(cloudSave.error || 'Akses pengesahan ditolak server.', 3);
      showToast(cloudSave.error || 'Akses pengesahan ditolak server.', 'error');
      throw new Error(cloudSave.error || 'Forbidden');
    }

    if (cloudSave.ok && cloudSave.item) {
      const recorded = store.upsertOutgoingLetterFromCloud(cloudSave.item);
      if (pdfBundle?.pdfBase64 && recorded?.id) {
        store.saveOutgoingPdfCache(recorded.id, { pdfBase64: pdfBundle.pdfBase64, ...pdfBundle.archivedPdfMeta });
      }
      if (cloudSave.syncRev && (!cloudUnitOverride || cloudUnitOverride === store.getActiveUnitId())) {
        setLastKnownSyncRev(cloudSave.syncRev);
      }
      if (clearAfterSave) {
        store.syncActiveDocumentNumberToNextOutgoing(true);
      } else if (syncActiveDocMode) {
        const finalPlacement = pdfBundle?.calibratedPlacement || workingEntryBase.qrPlacement || null;
        if (finalPlacement) {
          store.setActiveQrPlacement(finalPlacement, syncActiveDocMode);
        }
        store.setActiveDocumentVerification({
          outgoingId: recorded.id,
          isVerifiedSah: true,
          verificationStatus: 'sah',
          verificationId: recorded.verificationId || payload.verificationId,
          verificationUrl: recorded.verificationUrl || payload.verificationUrl,
          qrDataUrl,
          manageToken: recorded.manageToken || payload.manageToken,
          signerRole: recorded.signerRole || payload.signerRole,
          roleLabel: signerInfo.roleLabel,
          signerTitle: recorded.signerTitle || payload.signerTitle,
          signerName: recorded.signerName || payload.signerName,
          signerNip: recorded.signerNip ?? payload.signerNip,
          signerRank: recorded.signerRank || payload.signerRank,
          verificationStatement: recorded.verificationStatement || payload.verificationStatement,
          nomorSurat: recorded.nomorSurat,
          cloudSynced: true
        }, syncActiveDocMode);
      }

      if (downloadPdfAfterSave && pdfBundle?.pdfBlob) {
        downloadFile(pdfBundle.pdfBlob, pdfBundle.archivedPdfMeta.fileName, 'application/pdf');
      }

      await progress?.complete(
        pdfBundle?.pdfBase64
          ? `Surat #${String(recorded.sequenceNumber).padStart(3, '0')} resmi SAH & tersimpan sebagai PDF Tetap 1:1!`
          : `Surat #${String(recorded.sequenceNumber).padStart(3, '0')} resmi SAH & siap dicetak dengan Barcode QR!`
      );
      if (cloudSave.driveSync && !cloudSave.driveSync.ok && cloudSave.driveSync.error) {
        showToast(`Surat #${String(recorded.sequenceNumber).padStart(3, '0')} tersimpan di Server Cloud (Drive menyusul: ${cloudSave.driveSync.error}).`, 'info');
      }
      return { recorded, payload, qrDataUrl, pdfBlob: pdfBundle?.pdfBlob || null, cloudResult: cloudSave };
    }
  }

  progress?.update(88, 'Mendaftarkan verifikasi QR publik...', 3);
  const cloudResult = await registerVerificationInCloud(payload);

  const recorded = store.addOutgoingLetter({
    ...workingEntryBase,
    archiveFormat: resolvedArchiveFormat,
    hasArchivedPdf: Boolean(pdfBundle?.pdfBase64),
    ...(pdfBundle?.archivedPdfMeta ? {
      archivedPdfFileName: pdfBundle.archivedPdfMeta.fileName,
      archivedPdfPageCount: pdfBundle.archivedPdfMeta.pageCount,
      archivedPdfSizeBytes: pdfBundle.archivedPdfMeta.sizeBytes
    } : {}),
    signerRole: payload.signerRole,
    signerTitle: payload.signerTitle,
    signerName: payload.signerName,
    signerNip: payload.signerNip,
    signerRank: payload.signerRank,
    verificationId: payload.verificationId,
    verificationUrl: payload.verificationUrl,
    qrDataUrl,
    manageToken: payload.manageToken,
    verificationStatement: payload.verificationStatement,
    verificationDetails: payload.details,
    isVerifiedSah: true,
    verificationStatus: 'sah',
    cloudSynced: Boolean(cloudResult.ok),
    skipAutoAdvanceNumber: !clearAfterSave
  });

  if (pdfBundle?.pdfBase64 && recorded?.id) {
    store.saveOutgoingPdfCache(recorded.id, { pdfBase64: pdfBundle.pdfBase64, ...pdfBundle.archivedPdfMeta });
  }
  if (downloadPdfAfterSave && pdfBundle?.pdfBlob) {
    downloadFile(pdfBundle.pdfBlob, pdfBundle.archivedPdfMeta.fileName, 'application/pdf');
  }

  if (!clearAfterSave && syncActiveDocMode) {
    const finalPlacement = pdfBundle?.calibratedPlacement || workingEntryBase.qrPlacement || null;
    if (finalPlacement) {
      store.setActiveQrPlacement(finalPlacement, syncActiveDocMode);
    }
    store.setActiveDocumentVerification({
      outgoingId: recorded.id,
      isVerifiedSah: true,
      verificationStatus: 'sah',
      verificationId: payload.verificationId,
      verificationUrl: payload.verificationUrl,
      qrDataUrl,
      manageToken: payload.manageToken,
      signerRole: payload.signerRole,
      roleLabel: signerInfo.roleLabel,
      signerTitle: payload.signerTitle,
      signerName: payload.signerName,
      signerNip: payload.signerNip,
      signerRank: payload.signerRank,
      verificationStatement: payload.verificationStatement,
      nomorSurat: recorded.nomorSurat,
      cloudSynced: Boolean(cloudResult.ok)
    }, syncActiveDocMode);
  }

  if (!cloudResult.ok) {
    await progress?.fail(`Gagal sinkron pengesahan ke server (${cloudResult.error || 'offline'}). Surat tersimpan sebagai draft lokal.`, 3);
    showToast(
      `Surat #${String(recorded.sequenceNumber).padStart(3, '0')} disahkan secara lokal, namun sinkron cloud gagal: ${cloudResult.error || 'offline'}. Gunakan tombol Sync di Surat Keluar saat online.`,
      'warning'
    );
  } else {
    await progress?.complete(
      pdfBundle?.pdfBase64
        ? `Surat #${String(recorded.sequenceNumber).padStart(3, '0')} resmi SAH & dibekukan sebagai PDF 1:1!`
        : `Surat #${String(recorded.sequenceNumber).padStart(3, '0')} resmi SAH & siap dicetak dengan Barcode QR!`
    );
  }

  return { recorded, payload, qrDataUrl, pdfBlob: pdfBundle?.pdfBlob || null, cloudResult };
}

/**
 * Tahap Terpisah 1: Menerbitkan Barcode QR SAH ke kanvas aktif & portal verifikasi
 * TANPA mengunci/menyimpan ke Buku Surat Keluar terlebih dahulu, sehingga pengguna dapat
 * mengecek tata letak, mengedit teks, atau menggeser/mengubah ukuran QR sebelum mengunci.
 */
export async function issueCanvasQrOnly({
  entryBase,
  school,
  signerRole = 'kepala_sekolah',
  pageSheetEls = null,
  preferredQrSizePx = null,
  existingVerification = null,
  syncActiveDocMode = 'smart',
  skipPreFlightCheck = false
} = {}) {
  const st = store.getState();
  const effectiveSchool = school || store.getEffectiveSchoolForDocument(entryBase?.document) || st.schoolProfile || {};
  const effectiveRole = signerRole || resolveDefaultAllowedSignerRole(st.authUser, st.authPermissions);
  const signerInfo = buildSignerSelectionInfo(effectiveSchool, effectiveRole);

  if (!skipPreFlightCheck && typeof document !== 'undefined') {
    const preFlight = runDocumentPreFlightCheck({
      entryBase,
      docModel: entryBase?.document || null,
      school: effectiveSchool
    });
    if (!preFlight.ok) {
      const proceed = await confirmPreFlightModal({
        findings: preFlight.findings,
        actionLabel: 'Terbitkan Barcode QR di Kanvas'
      });
      if (!proceed) {
        const cancelErr = new Error('Penerbitan QR ditunda agar Anda dapat melengkapi dokumen terlebih dahulu.');
        cancelErr.isPreFlightCancelled = true;
        throw cancelErr;
      }
    }
  }

  const roleCheck = canSignWithRole(st.authUser, st.authPermissions, effectiveRole);
  if (!roleCheck.allowed) {
    showToast(roleCheck.reason || 'Anda tidak memiliki izin langsung untuk menerbitkan QR pejabat ini.', 'error');
    throw new Error(roleCheck.reason || 'Akses pengesahan ditolak.');
  }

  const progress = (typeof document !== 'undefined')
    ? createSahkanProgressController({
        title: 'Menerbitkan Barcode QR ke Kanvas',
        subtitle: `${entryBase?.title || 'Surat Dinas'} • Pejabat: ${effectiveRole === 'tata_usaha' ? 'Tata Usaha' : 'Kepala Sekolah'}`,
        steps: [
          'Validasi otorisasi & persiapan dokumen',
          'Membuat & mengalibrasi Barcode QR SAH',
          'Mendaftarkan verifikasi publik & pasang di kanvas'
        ]
      })
    : null;

  try {
    progress?.update(25, 'Menyiapkan data verifikasi QR...', 0);
    const workingEntryBase = { ...entryBase };
    const authToken = getStoredAuthToken();

    if (authToken && existingVerification?.verificationId && !existingVerification?.outgoingId) {
      try {
        await deleteOutgoingCloud('', {
          unitId: canSwitchUnits(st.authUser) ? (effectiveSchool?.unitId || '') : '',
          verificationId: existingVerification.verificationId,
          fromQrDelete: true
        });
      } catch {}
    }

    progress?.update(58, 'Membuat Barcode QR & menyesuaikan ukuran jelas di kertas...', 1);
    const payload = buildVerificationPayload({
      entry: workingEntryBase,
      school: effectiveSchool,
      signerRole: effectiveRole
    });
    const qrDataUrl = generateQrPngDataUrl(payload.verificationUrl);

    let lockedPlacement = null;
    if (workingEntryBase?.document) {
      const desiredQrSizePx = Number.isFinite(Number(preferredQrSizePx)) && Number(preferredQrSizePx) > 0
        ? clampOutgoingQrSizePx(preferredQrSizePx, 94)
        : clampOutgoingQrSizePx(workingEntryBase.qrPlacement?.sizePx || getSavedOutgoingQrSizePx(94), 94);
      const pageCountHint = Math.max(1, Array.isArray(pageSheetEls) ? pageSheetEls.filter(Boolean).length : 1);
      const rawQrSeed = workingEntryBase.qrPlacement || workingEntryBase.document?.qrPlacement || null;
      const seededPlacement = rawQrSeed
        ? normalizeQrPlacement({ ...rawQrSeed, sizePx: desiredQrSizePx }, pageCountHint)
        : normalizeQrPlacement({
            ...findPreferredSignatureQrPlacement(workingEntryBase.document, pageCountHint, effectiveSchool),
            sizePx: desiredQrSizePx
          }, pageCountHint);
      lockedPlacement = typeof window !== 'undefined'
        ? resolveEffectiveVectorQrPlacement({
            mode: 'qr',
            qrDataUrl,
            qrPlacement: seededPlacement,
            docModel: workingEntryBase.document,
            pageSheetEls,
            school: effectiveSchool,
            preserveExplicitSize: true
          })
        : seededPlacement;
    }

    progress?.update(85, 'Mendaftarkan keaslian QR ke portal verifikasi...', 2);
    const cloudResult = await registerVerificationInCloud(payload);

    if (lockedPlacement && syncActiveDocMode) {
      store.setActiveQrPlacement(lockedPlacement, syncActiveDocMode);
    }
    const nextVerif = {
      outgoingId: '',
      isVerifiedSah: true,
      verificationStatus: 'sah',
      verificationId: payload.verificationId,
      verificationUrl: payload.verificationUrl,
      qrDataUrl,
      manageToken: payload.manageToken,
      signerRole: payload.signerRole,
      roleLabel: signerInfo.roleLabel,
      signerTitle: payload.signerTitle,
      signerName: payload.signerName,
      signerNip: payload.signerNip,
      signerRank: payload.signerRank,
      verificationStatement: payload.verificationStatement,
      nomorSurat: workingEntryBase.nomorSurat,
      cloudSynced: Boolean(cloudResult?.ok)
    };
    if (syncActiveDocMode) {
      store.setActiveDocumentVerification(nextVerif, syncActiveDocMode);
    }

    await progress?.complete('Barcode QR SAH aktif di kanvas! Silakan rapikan posisi lalu klik "Simpan ke Surat Keluar" saat sudah pas.');
    return { payload, qrDataUrl, placement: lockedPlacement, verification: nextVerif, cloudResult };
  } catch (err) {
    await progress?.fail(err?.message || 'Gagal menerbitkan QR kanvas.', 1);
    throw err;
  }
}

/**
 * Memperbarui arsip Surat Keluar yang sudah tercatat langsung dari editor Word Pro
 * ketika dokumen tersebut masih terbuka (tanpa membuat nomor urut baru / duplikat).
 */
export async function updateExistingOutgoingFromEditor({
  outgoingId,
  entryBase,
  school,
  signerRole = 'kepala_sekolah',
  archiveFormat = 'pdf',
  downloadPdfAfterSave = false,
  pageSheetEls = null,
  preferredQrSizePx = null,
  existingVerification = null,
  syncActiveDocMode = 'smart'
} = {}) {
  const cleanOutId = String(outgoingId || existingVerification?.outgoingId || '').trim();
  if (!cleanOutId) {
    throw new Error('ID Surat Keluar aktif tidak ditemukan untuk diperbarui.');
  }
  const st = store.getState();
  const existingItem = store.getOutgoingLetters().find(x => x.id === cleanOutId) || {};
  const effectiveSchool = school || store.getEffectiveSchoolForDocument(entryBase?.document) || st.schoolProfile || {};
  const cloudUnitOverride = canSwitchUnits(st.authUser) ? (effectiveSchool?.unitId || existingItem.unitId || '') : '';
  const effectiveRole = signerRole || existingVerification?.signerRole || existingItem.signerRole || resolveDefaultAllowedSignerRole(st.authUser, st.authPermissions);
  const signerInfo = buildSignerSelectionInfo(effectiveSchool, effectiveRole);
  const resolvedArchiveFormat = archiveFormat === 'docx' ? 'docx' : 'pdf';
  const authToken = getStoredAuthToken();

  const ver = existingVerification || (entryBase?.document?.verification?.isVerifiedSah ? entryBase.document.verification : null);
  const isSah = Boolean((ver?.isVerifiedSah || existingItem.isVerifiedSah) && (ver?.qrDataUrl || existingItem.qrDataUrl));
  const qrDataUrl = ver?.qrDataUrl || existingItem.qrDataUrl || '';

  const progress = (typeof document !== 'undefined')
    ? createSahkanProgressController({
        title: 'Memperbarui Surat Keluar dari Word Pro',
        subtitle: `${entryBase?.title || existingItem.title || 'Surat Resmi'} • #${String(existingItem.sequenceNumber || entryBase?.sequenceNumber || 0).padStart(3, '0')}`,
        steps: [
          'Mengkalibrasi ulang posisi Barcode QR & tata letak',
          resolvedArchiveFormat === 'pdf' ? 'Menyusun ulang PDF 1:1 Anti-Rusak' : 'Menyusun ulang berkas Word (.docx)',
          'Memperbarui arsip Surat Keluar di server cloud'
        ]
      })
    : null;

  try {
    progress?.update(22, 'Menyelaraskan tata letak & posisi Barcode QR terbaru...', 0);
    const workingEntryBase = {
      ...entryBase,
      id: cleanOutId,
      sequenceNumber: existingItem.sequenceNumber || entryBase?.sequenceNumber,
      year: existingItem.year || entryBase?.year,
      nomorSurat: entryBase?.nomorSurat || existingItem.nomorSurat,
      verificationId: ver?.verificationId || existingItem.verificationId || '',
      verificationUrl: ver?.verificationUrl || existingItem.verificationUrl || '',
      qrDataUrl
    };

    let pdfBundle = null;
    let docxBase64 = '';
    if (workingEntryBase?.document && typeof window !== 'undefined') {
      const desiredQrSizePx = Number.isFinite(Number(preferredQrSizePx)) && Number(preferredQrSizePx) > 0
        ? clampOutgoingQrSizePx(preferredQrSizePx, 94)
        : clampOutgoingQrSizePx(workingEntryBase.qrPlacement?.sizePx || existingItem.qrPlacement?.sizePx || getSavedOutgoingQrSizePx(94), 94);
      const pageCountHint = Math.max(1, Array.isArray(pageSheetEls) ? pageSheetEls.filter(Boolean).length : 1);
      const rawQrSeed = workingEntryBase.qrPlacement || workingEntryBase.document?.qrPlacement || existingItem.qrPlacement || null;
      const seededPlacement = rawQrSeed
        ? normalizeQrPlacement({ ...rawQrSeed, sizePx: desiredQrSizePx }, pageCountHint)
        : normalizeQrPlacement({
            ...findPreferredSignatureQrPlacement(workingEntryBase.document, pageCountHint, effectiveSchool),
            sizePx: desiredQrSizePx
          }, pageCountHint);
      const lockedPlacement = resolveEffectiveVectorQrPlacement({
        mode: isSah ? 'qr' : 'manual',
        qrDataUrl,
        qrPlacement: seededPlacement,
        docModel: workingEntryBase.document,
        pageSheetEls,
        school: effectiveSchool,
        preserveExplicitSize: true
      });
      if (lockedPlacement) {
        workingEntryBase.qrPlacement = lockedPlacement;
        workingEntryBase.document = { ...workingEntryBase.document, qrPlacement: lockedPlacement };
      }

      progress?.update(58, resolvedArchiveFormat === 'pdf' ? 'Membekukan ulang PDF 1:1...' : 'Menyusun ulang file Word (.docx)...', 1);
      if (resolvedArchiveFormat === 'pdf') {
        try {
          pdfBundle = await buildFrozenOutgoingVectorPdf({
            docModel: workingEntryBase.document,
            qrDataUrl,
            qrPlacement: workingEntryBase.qrPlacement || null,
            pageSheetEls,
            signerRole: effectiveRole,
            signerName: workingEntryBase.signerName || signerInfo.signerName,
            school: effectiveSchool,
            entryBase: workingEntryBase
          });
          if (pdfBundle?.calibratedPlacement) {
            workingEntryBase.qrPlacement = pdfBundle.calibratedPlacement;
            workingEntryBase.document = { ...workingEntryBase.document, qrPlacement: pdfBundle.calibratedPlacement };
          }
        } catch (pdfErr) {
          console.warn('[Update Outgoing] Gagal rebuild PDF 1:1:', pdfErr);
        }
      }
      if (authToken && (!pdfBundle || resolvedArchiveFormat !== 'pdf')) {
        try {
          const exportDoc = applySignatureModeToDocModel(workingEntryBase.document, isSah
            ? {
                mode: 'qr',
                qrDataUrl,
                verificationUrl: workingEntryBase.verificationUrl,
                signerRole: effectiveRole,
                signerInfo,
                school: effectiveSchool,
                syncSignerFields: false
              }
            : { mode: 'manual' });
          const blob = await renderDocx(exportDoc, 'blob');
          docxBase64 = await blobToBase64(blob);
        } catch {}
      }
    }

    progress?.update(82, 'Mengirim pembaruan ke Surat Keluar...', 2);
    let updatedItem = {
      ...existingItem,
      ...workingEntryBase,
      signerRole: effectiveRole,
      signerTitle: signerInfo.signerTitle,
      signerName: workingEntryBase.signerName || signerInfo.signerName,
      signerNip: signerInfo.signerNip,
      signerRank: signerInfo.signerRank,
      archiveFormat: resolvedArchiveFormat,
      hasArchivedPdf: Boolean(pdfBundle?.pdfBase64 || existingItem.hasArchivedPdf),
      ...(pdfBundle?.archivedPdfMeta ? {
        archivedPdfFileName: pdfBundle.archivedPdfMeta.fileName,
        archivedPdfPageCount: pdfBundle.archivedPdfMeta.pageCount,
        archivedPdfSizeBytes: pdfBundle.archivedPdfMeta.sizeBytes
      } : {}),
      documentSnapshot: workingEntryBase.document || existingItem.documentSnapshot || null
    };

    let cloudRes = { ok: false, skipped: true };
    if (authToken) {
      cloudRes = await updateOutgoingFromEditorCloud({
        outgoingId: cleanOutId,
        signerRole: effectiveRole,
        archiveFormat: resolvedArchiveFormat,
        docxBase64,
        ...(pdfBundle?.pdfBase64 ? {
          pdfBase64: pdfBundle.pdfBase64,
          archivedPdfMeta: pdfBundle.archivedPdfMeta
        } : {}),
        entry: updatedItem
      }, cloudUnitOverride);
      if (!cloudRes?.ok) {
        if (cloudRes?.status === 404) {
          cloudRes = await recordOutgoingCloud({
            authorizeSah: isSah,
            signerRole: effectiveRole,
            archiveFormat: resolvedArchiveFormat,
            docxBase64,
            ...(pdfBundle?.pdfBase64 ? {
              pdfBase64: pdfBundle.pdfBase64,
              archivedPdfMeta: pdfBundle.archivedPdfMeta
            } : {}),
            entry: {
              ...updatedItem,
              id: cleanOutId
            }
          }, cloudUnitOverride);
        }
        if (!cloudRes?.ok) {
          throw new Error(cloudRes?.error || 'Gagal memperbarui arsip Surat Keluar di server cloud.');
        }
      }
      if (cloudRes.item) {
        updatedItem = store.upsertOutgoingLetterFromCloud({
          ...updatedItem,
          ...cloudRes.item,
          ...(pdfBundle?.pdfBase64 ? { archivedPdfBase64: pdfBundle.pdfBase64 } : {})
        });
      } else {
        updatedItem = store.upsertOutgoingLetterFromCloud(updatedItem);
      }
      if (cloudRes.syncRev && (!cloudUnitOverride || cloudUnitOverride === store.getActiveUnitId())) {
        setLastKnownSyncRev(cloudRes.syncRev);
      }
    } else {
      updatedItem = store.upsertOutgoingLetterFromCloud(updatedItem);
    }

    if (pdfBundle?.pdfBase64 && updatedItem?.id) {
      store.saveOutgoingPdfCache(updatedItem.id, { pdfBase64: pdfBundle.pdfBase64, ...pdfBundle.archivedPdfMeta });
    }
    if (downloadPdfAfterSave && pdfBundle?.pdfBlob) {
      downloadFile(pdfBundle.pdfBlob, pdfBundle.archivedPdfMeta.fileName, 'application/pdf');
    }
    if (syncActiveDocMode) {
      const finalPlacement = pdfBundle?.calibratedPlacement || workingEntryBase.qrPlacement || null;
      if (finalPlacement) {
        store.setActiveQrPlacement(finalPlacement, syncActiveDocMode);
      }
      if (isSah) {
        store.setActiveDocumentVerification({
          ...(ver || {}),
          outgoingId: updatedItem.id,
          isVerifiedSah: true,
          verificationStatus: 'sah',
          verificationId: updatedItem.verificationId || ver?.verificationId || '',
          verificationUrl: updatedItem.verificationUrl || ver?.verificationUrl || '',
          qrDataUrl,
          manageToken: updatedItem.manageToken || ver?.manageToken || '',
          signerRole: updatedItem.signerRole || effectiveRole,
          roleLabel: signerInfo.roleLabel,
          signerTitle: updatedItem.signerTitle || signerInfo.signerTitle,
          signerName: updatedItem.signerName || signerInfo.signerName,
          signerNip: updatedItem.signerNip ?? signerInfo.signerNip,
          signerRank: updatedItem.signerRank || signerInfo.signerRank,
          verificationStatement: updatedItem.verificationStatement || ver?.verificationStatement || '',
          nomorSurat: updatedItem.nomorSurat,
          cloudSynced: Boolean(cloudRes.ok)
        }, syncActiveDocMode);
      }
    }

    await progress?.complete(`✓ Surat Keluar #${String(updatedItem.sequenceNumber || 0).padStart(3, '0')} berhasil diperbarui dari Word Pro!`);
    return { recorded: updatedItem, qrDataUrl, pdfBlob: pdfBundle?.pdfBlob || null, cloudResult: cloudRes };
  } catch (err) {
    await progress?.fail(err?.message || 'Gagal memperbarui Surat Keluar.', 2);
    throw err;
  }
}

const PAPER_MM_DIMENSIONS = {
  a4: { w: '210mm', h: '297mm' },
  f4: { w: '215mm', h: '330mm' },
  letter: { w: '215.9mm', h: '279.4mm' },
  legal: { w: '215.9mm', h: '355.6mm' }
};

export function normalizeMarginToCm(val, fallbackCm = 2.0) {
  const num = Number(val);
  if (!Number.isFinite(num) || num <= 0) return fallbackCm;
  const cm = num > 50 ? num / 567 : num;
  return Number(Math.max(0.4, Math.min(8.0, cm)).toFixed(2));
}

export function buildPrintPageCssRule({ paperSize, orientation, margins } = {}) {
  const opts = typeof store?.getLetterOptions === 'function' ? store.getLetterOptions() : {};
  const sizeKey = String(paperSize || opts?.paperSize || 'a4').toLowerCase();
  const orient = String(orientation || opts?.orientation || 'portrait').toLowerCase() === 'landscape' ? 'landscape' : 'portrait';
  const dim = PAPER_MM_DIMENSIONS[sizeKey] || PAPER_MM_DIMENSIONS.a4;
  const pageSizeCss = orient === 'landscape' ? `${dim.h} ${dim.w}` : `${dim.w} ${dim.h}`;
  const rawMargins = margins || opts?.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
  const mTop = normalizeMarginToCm(rawMargins.top, 2.0);
  const mRight = normalizeMarginToCm(rawMargins.right, 2.0);
  const mBottom = normalizeMarginToCm(rawMargins.bottom, 2.0);
  const mLeft = normalizeMarginToCm(rawMargins.left, 2.5);
  return `@page { size: ${pageSizeCss}; margin: ${mTop}cm ${mRight}cm ${mBottom}cm ${mLeft}cm; }`;
}

export function syncGlobalPrintPageStyle(options = {}) {
  if (typeof document === 'undefined' || !document.head) return;
  let styleEl = document.getElementById('live-print-page-style');
  if (!styleEl) {
    styleEl = document.createElement('style');
    styleEl.id = 'live-print-page-style';
    document.head.appendChild(styleEl);
  }
  styleEl.textContent = buildPrintPageCssRule(options);
}

/**
 * Synchronize @page physical size and margins with active document dimensions (A4/F4/Letter/Legal + orientation),
 * reset desk scroll offset so Page 1 top is never clipped, and trigger window.print().
 */
export function runSafeWindowPrint({
  paperSize,
  orientation,
  margins,
  onAfterPrint = null,
  fallbackTimeoutMs = 1500
} = {}) {
  const cssRule = buildPrintPageCssRule({ paperSize, orientation, margins });
  syncGlobalPrintPageStyle({ paperSize, orientation, margins });

  document.getElementById('dynamic-print-page-style')?.remove();
  const pageStyleEl = document.createElement('style');
  pageStyleEl.id = 'dynamic-print-page-style';
  pageStyleEl.textContent = cssRule;
  document.head.appendChild(pageStyleEl);

  const desks = Array.from(document.querySelectorAll('.word-desk'));
  const savedScrolls = desks.map(el => ({ el, top: el.scrollTop, left: el.scrollLeft }));
  desks.forEach(el => {
    el.scrollTop = 0;
    el.scrollLeft = 0;
  });

  // Lepaskan sementara lebar/skala inline dari wrapper zoom agar browser mencetak 1:1 (tanpa shrink-to-fit & border drop)
  const zoomResetRecords = [];
  document.querySelectorAll('.ws-paper-zoom-box, .smart-pages-stack, .word-sheet-wrapper').forEach(el => {
    zoomResetRecords.push({
      el,
      width: el.style.width,
      minHeight: el.style.minHeight,
      transform: el.style.transform
    });
    el.style.width = '100%';
    el.style.minHeight = '0';
    el.style.transform = 'none';
  });

  let cleaned = false;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    window.removeEventListener('afterprint', cleanup);
    pageStyleEl.remove();
    zoomResetRecords.forEach(({ el, width, minHeight, transform }) => {
      if (el && document.body.contains(el)) {
        el.style.width = width;
        el.style.minHeight = minHeight;
        el.style.transform = transform;
      }
    });
    savedScrolls.forEach(({ el, top, left }) => {
      if (el && document.body.contains(el)) {
        el.scrollTop = top;
        el.scrollLeft = left;
      }
    });
    if (typeof onAfterPrint === 'function') onAfterPrint();
  };

  window.addEventListener('afterprint', cleanup, { once: true });
  requestAnimationFrame(() => {
    window.print();
    setTimeout(cleanup, fallbackTimeoutMs);
  });
}

/**
 * Build crisp visual QR box HTML for print sheets (Lembar Kerja, Word Pro, Surat Keluar).
 * Displays single clean caption "Disahkan secara elektronik" (signer name is printed below).
 */
export function buildPrintQrBoxHtml({
  qrDataUrl,
  signerRole = 'kepala_sekolah',
  principalName = '',
  signerName = '',
  school = null
} = {}) {
  const activeSchool = school || (typeof store?.getState === 'function' ? store.getState().schoolProfile : {}) || {};
  const caption = buildQrCaptionLines({
    signerRole,
    school: activeSchool,
    principalName,
    signerName
  });

  return `
    <div class="qr-sig-print-box" data-temp-qr="true">
      <img src="${escPrintHtml(qrDataUrl)}" alt="Barcode QR Pengesahan Surat" class="qr-sig-img" />
      <div class="qr-sig-caption">
        <div>${escPrintHtml(caption.line1)}</div>
      </div>
    </div>
  `.trim();
}

/**
 * Mencetak berkas Blob PDF Vektor melalui hidden iframe (langsung memicu dialog cetak printer native
 * dengan pratinjau PDF vektor tajam 1:1 tanpa bug CSS/scrollbar browser).
 * Mengembalikan `true` jika berhasil dipicu; `false` agar pemanggil dapat fallback aman ke window.print().
 */
export function printVectorPdfBlob(pdfBlob, { onAfterPrint = null } = {}) {
  if (typeof window === 'undefined' || typeof document === 'undefined' || !pdfBlob) {
    return Promise.resolve(false);
  }
  const ua = navigator.userAgent || '';
  const isMobileOrSafari = /Android|iPhone|iPad|iPod/i.test(ua) || (/Safari/i.test(ua) && !/Chrome|Chromium|Edg|OPR/i.test(ua));
  if (isMobileOrSafari) {
    return Promise.resolve(false);
  }

  return new Promise((resolve) => {
    const blobUrl = URL.createObjectURL(pdfBlob);
    const iframe = document.createElement('iframe');
    iframe.setAttribute('aria-hidden', 'true');
    iframe.style.cssText = 'position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0;pointer-events:none;';

    let settled = false;
    let cleaned = false;
    const cleanup = () => {
      if (cleaned) return;
      cleaned = true;
      setTimeout(() => {
        iframe.remove();
        try { URL.revokeObjectURL(blobUrl); } catch {}
      }, 1500);
      if (typeof onAfterPrint === 'function') onAfterPrint();
    };

    const failTimer = setTimeout(() => {
      if (!settled) {
        settled = true;
        iframe.remove();
        try { URL.revokeObjectURL(blobUrl); } catch {}
        resolve(false);
      }
    }, 3500);

    iframe.onload = () => {
      if (settled) return;
      settled = true;
      clearTimeout(failTimer);
      try {
        const win = iframe.contentWindow;
        if (!win || typeof win.print !== 'function') {
          iframe.remove();
          try { URL.revokeObjectURL(blobUrl); } catch {}
          resolve(false);
          return;
        }
        win.addEventListener('afterprint', cleanup, { once: true });
        setTimeout(() => {
          try {
            win.focus();
            win.print();
            resolve(true);
            setTimeout(cleanup, 60000);
          } catch {
            iframe.remove();
            try { URL.revokeObjectURL(blobUrl); } catch {}
            resolve(false);
          }
        }, 120);
      } catch {
        iframe.remove();
        try { URL.revokeObjectURL(blobUrl); } catch {}
        resolve(false);
      }
    };

    iframe.onerror = () => {
      if (settled) return;
      settled = true;
      clearTimeout(failTimer);
      iframe.remove();
      try { URL.revokeObjectURL(blobUrl); } catch {}
      resolve(false);
    };

    iframe.src = blobUrl;
    document.body.appendChild(iframe);
  });
}

/**
 * Menyusun `DocumentModel` menjadi PDF Vektor Murni lalu langsung mengirimnya ke dialog cetak printer.
 */
export async function printDocModelAsVectorPdf({
  docModel,
  mode = 'manual',
  qrDataUrl = '',
  qrPlacement = null,
  signerRole = 'kepala_sekolah',
  signerName = '',
  school = null,
  paperSize,
  orientation,
  margins,
  fontFamily,
  fontSize,
  lineHeight,
  pageNumberPosition,
  headerFooter = null,
  watermark = null,
  onAfterPrint = null
} = {}) {
  if (!docModel || !Array.isArray(docModel.blocks) || docModel.blocks.length === 0) {
    return false;
  }
  try {
    const opts = typeof store?.getLetterOptions === 'function' ? store.getLetterOptions() : {};
    const res = await renderDocModelToVectorPdf(docModel, {
      outputType: 'blob',
      paperSize,
      orientation,
      margins,
      fontFamily,
      fontSize,
      lineHeight,
      pageNumberPosition,
      headerFooter: headerFooter || opts?.headerFooter,
      watermark: watermark || opts?.watermark,
      qrDataUrl: mode === 'qr' ? qrDataUrl : '',
      qrPlacement: mode === 'qr' ? qrPlacement : null,
      signatureMode: mode,
      signerRole,
      signerName,
      schoolProfile: school
    });
    return await printVectorPdfBlob(res.data, { onAfterPrint });
  } catch (err) {
    console.warn('[VectorPDF Print] Gagal merender PDF vektor, beralih ke cetak browser:', err);
    return false;
  }
}

let previewPdfJsPromise = null;
async function getPreviewPdfJsLib() {
  if (!previewPdfJsPromise) {
    previewPdfJsPromise = (async () => {
      const pdfUrl = new URL('../../vendor/pdf.min.mjs', import.meta.url).href;
      const workerUrl = new URL('../../vendor/pdf.worker.min.mjs', import.meta.url).href;
      const mod = await import(/* @vite-ignore */ pdfUrl);
      const pdfjs = mod?.default || mod;
      if (pdfjs?.GlobalWorkerOptions) {
        pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
      }
      return pdfjs;
    })();
  }
  return previewPdfJsPromise;
}

/**
 * Resolves exact effective QR placement & DOM anchor from live canvas sheets so Vector PDF
 * matches screen 1:1.
 */
export function resolveEffectiveVectorQrPlacement({
  mode = 'manual',
  qrDataUrl = '',
  qrPlacement = null,
  docModel = null,
  pageSheetEls = null,
  school = null,
  preserveExplicitSize = false
} = {}) {
  const liveSheets = Array.isArray(pageSheetEls) ? pageSheetEls.filter(Boolean) : [];
  const pageCountHint = liveSheets.length > 0 ? liveSheets.length : 1;
  if (mode !== 'qr' || !qrDataUrl || !docModel) return null;
  let effectivePlacement = qrPlacement
    ? normalizeQrPlacement(qrPlacement, pageCountHint)
    : findPreferredSignatureQrPlacement(docModel, pageCountHint, school || {});
  if (liveSheets.length > 0) {
    if (!qrPlacement?.customPositioned) {
      const liveStages = liveSheets
        .map(s => s.querySelector(':scope > .floating-qr-stage') || s.querySelector('.floating-qr-stage'))
        .filter(Boolean);
      if (liveStages.length > 0) {
        effectivePlacement = calibratePlacementFromDom(liveStages, effectivePlacement, effectivePlacement.sizePx, {
          docModel,
          school: school || {},
          preserveExplicitSize
        });
      }
    }
    const liveAnchor = measureQrDomAnchor(liveSheets, effectivePlacement);
    if (liveAnchor) {
      effectivePlacement = normalizeQrPlacement({ ...effectivePlacement, domAnchor: liveAnchor }, pageCountHint);
    }
  }
  return effectivePlacement;
}

/**
 * Modal Pratinjau Cetak PDF Vektor 1:1 langsung di layar (dengan navigasi 1..N, zoom, Unduh PDF & Cetak).
 */
export async function openVectorPdfPrintPreviewModal({
  docModel,
  mode = 'manual',
  qrDataUrl = '',
  qrPlacement = null,
  pageSheetEls = null,
  signerRole = 'kepala_sekolah',
  signerName = '',
  school = null,
  paperSize,
  orientation,
  margins,
  fontFamily,
  fontSize,
  lineHeight,
  pageNumberPosition,
  headerFooter = null,
  watermark = null,
  filename = 'dokumen-pratinjau.pdf',
  onAfterPrint = null
} = {}) {
  if (!docModel || !Array.isArray(docModel.blocks) || docModel.blocks.length === 0) {
    showToast('Dokumen masih kosong untuk dipratinjau.', 'info');
    return;
  }

  document.getElementById('vector-pdf-preview-modal')?.remove();

  const opts = typeof store?.getLetterOptions === 'function' ? store.getLetterOptions() : {};
  const effectivePlacement = resolveEffectiveVectorQrPlacement({
    mode,
    qrDataUrl,
    qrPlacement,
    docModel,
    pageSheetEls,
    school
  });

  const modal = document.createElement('div');
  modal.id = 'vector-pdf-preview-modal';
  modal.className = 'modal-overlay vpdf-preview-overlay';
  modal.innerHTML = `
    <div class="vpdf-preview-dialog" role="dialog" aria-modal="true" aria-label="Pratinjau Cetak PDF Vektor 1:1">
      <div class="vpdf-preview-header">
        <div class="vpdf-preview-title-wrap">
          <span class="vpdf-preview-badge">1:1 PDF Vektor</span>
          <div>
            <h3>Pratinjau Cetak Persis Layar &amp; Printer</h3>
            <p class="vpdf-preview-subtitle">Cek posisi Barcode QR, Kop, Header/Footer, Watermark &amp; Nomor Halaman sebelum mencetak.</p>
          </div>
        </div>
        <div class="vpdf-preview-controls">
          <div class="vpdf-nav-group">
            <button type="button" id="vpdf-prev-page" class="btn btn-secondary btn-sm" title="Halaman Sebelumnya" disabled>◀</button>
            <span id="vpdf-page-indicator" class="vpdf-page-indicator">Hal - / -</span>
            <button type="button" id="vpdf-next-page" class="btn btn-secondary btn-sm" title="Halaman Berikutnya" disabled>▶</button>
          </div>
          <select id="vpdf-zoom-select" class="form-control vpdf-zoom-select" title="Perbesaran Pratinjau">
            <option value="fit">Pas Lebar</option>
            <option value="0.75">75%</option>
            <option value="1" selected>100% (Asli)</option>
            <option value="1.25">125%</option>
            <option value="1.5">150%</option>
          </select>
          <button type="button" id="vpdf-toggle-all" class="btn btn-secondary btn-sm" title="Tampilkan semua halaman sekaligus">Semua Hal</button>
          <button type="button" id="vpdf-download-btn" class="btn btn-secondary btn-sm" disabled>⬇ Unduh PDF</button>
          <button type="button" id="vpdf-print-btn" class="btn btn-primary btn-sm" disabled>🖨️ Cetak Sekarang</button>
          <button type="button" id="vpdf-close-btn" class="modal-close" title="Tutup Pratinjau">&times;</button>
        </div>
      </div>
      <div id="vpdf-preview-body" class="vpdf-preview-body">
        <div class="vpdf-loading-state">Memproses PDF Vektor 1:1...</div>
      </div>
    </div>
  `;

  document.body.appendChild(modal);

  const bodyEl = modal.querySelector('#vpdf-preview-body');
  const prevBtn = modal.querySelector('#vpdf-prev-page');
  const nextBtn = modal.querySelector('#vpdf-next-page');
  const pageIndicatorEl = modal.querySelector('#vpdf-page-indicator');
  const zoomSelectEl = modal.querySelector('#vpdf-zoom-select');
  const toggleAllBtn = modal.querySelector('#vpdf-toggle-all');
  const downloadBtn = modal.querySelector('#vpdf-download-btn');
  const printBtn = modal.querySelector('#vpdf-print-btn');
  const closeBtn = modal.querySelector('#vpdf-close-btn');

  let pdfBlob = null;
  let pdfDoc = null;
  let currentPage = 1;
  let totalPages = 1;
  let showAllPages = false;
  let closed = false;

  const cleanup = () => {
    if (closed) return;
    closed = true;
    window.removeEventListener('keydown', onKeyDown);
    if (pdfDoc && typeof pdfDoc.destroy === 'function') {
      pdfDoc.destroy().catch(() => {});
    }
    modal.remove();
  };

  const onKeyDown = (e) => {
    if (e.key === 'Escape') {
      cleanup();
    } else if (!showAllPages && e.key === 'ArrowLeft' && currentPage > 1) {
      currentPage -= 1;
      void renderPreviewPages();
    } else if (!showAllPages && e.key === 'ArrowRight' && currentPage < totalPages) {
      currentPage += 1;
      void renderPreviewPages();
    }
  };
  window.addEventListener('keydown', onKeyDown);
  closeBtn.onclick = cleanup;
  modal.addEventListener('click', (e) => {
    if (e.target === modal) cleanup();
  });

  const renderSinglePdfPageToCanvas = async (pageNum, scaleRatio) => {
    const page = await pdfDoc.getPage(pageNum);
    const baseViewport = page.getViewport({ scale: 1 });
    let effectiveScale = scaleRatio;
    if (zoomSelectEl.value === 'fit') {
      const availWidth = Math.max(320, (bodyEl.clientWidth || 720) - 64);
      effectiveScale = Math.min(1.8, Math.max(0.55, availWidth / baseViewport.width));
    }
    const dpr = Math.min(2, window.devicePixelRatio || 1);
    const viewport = page.getViewport({ scale: effectiveScale });
    const renderViewport = page.getViewport({ scale: effectiveScale * dpr });

    const card = document.createElement('div');
    card.className = 'vpdf-page-card';
    const label = document.createElement('div');
    label.className = 'vpdf-page-caption';
    label.textContent = `Halaman ${pageNum} dari ${totalPages}`;
    const canvas = document.createElement('canvas');
    canvas.className = 'vpdf-page-canvas';
    canvas.width = Math.ceil(renderViewport.width);
    canvas.height = Math.ceil(renderViewport.height);
    canvas.style.width = `${Math.round(viewport.width)}px`;
    canvas.style.height = `${Math.round(viewport.height)}px`;

    const ctx = canvas.getContext('2d');
    await page.render({ canvasContext: ctx, viewport: renderViewport }).promise;
    card.appendChild(label);
    card.appendChild(canvas);
    return card;
  };

  const renderPreviewPages = async () => {
    if (closed || !pdfDoc) return;
    const rawZoom = zoomSelectEl.value === 'fit' ? 1 : Number(zoomSelectEl.value || 1);
    pageIndicatorEl.textContent = showAllPages
      ? `Semua (${totalPages} Hal)`
      : `Hal ${currentPage} / ${totalPages}`;
    prevBtn.disabled = showAllPages || currentPage <= 1;
    nextBtn.disabled = showAllPages || currentPage >= totalPages;
    toggleAllBtn.classList.toggle('is-active', showAllPages);

    bodyEl.innerHTML = '';
    const pagesToRender = showAllPages
      ? Array.from({ length: totalPages }, (_, i) => i + 1)
      : [currentPage];

    for (const pNum of pagesToRender) {
      if (closed) return;
      const card = await renderSinglePdfPageToCanvas(pNum, rawZoom);
      if (!closed) bodyEl.appendChild(card);
    }
  };

  prevBtn.onclick = () => {
    if (currentPage > 1) {
      currentPage -= 1;
      void renderPreviewPages();
    }
  };
  nextBtn.onclick = () => {
    if (currentPage < totalPages) {
      currentPage += 1;
      void renderPreviewPages();
    }
  };
  zoomSelectEl.onchange = () => {
    void renderPreviewPages();
  };
  toggleAllBtn.onclick = () => {
    showAllPages = !showAllPages;
    void renderPreviewPages();
  };
  downloadBtn.onclick = () => {
    if (!pdfBlob) return;
    downloadFile(pdfBlob, filename || 'dokumen.pdf', 'application/pdf');
    showToast(`File PDF vektor "${filename}" diunduh.`, 'success');
  };
  printBtn.onclick = async () => {
    if (!pdfBlob) return;
    printBtn.disabled = true;
    printBtn.textContent = 'Membuka dialog cetak...';
    try {
      const ok = await printVectorPdfBlob(pdfBlob, { onAfterPrint });
      if (!ok) {
        const blobUrl = URL.createObjectURL(pdfBlob);
        const win = window.open(blobUrl, '_blank', 'noopener');
        if (!win) {
          downloadFile(pdfBlob, filename || 'dokumen.pdf', 'application/pdf');
        }
        setTimeout(() => { try { URL.revokeObjectURL(blobUrl); } catch {} }, 60000);
        showToast('Perangkat ini tidak mendukung dialog cetak iframe langsung — PDF dibuka / diunduh untuk dicetak.', 'info');
      }
    } finally {
      if (!closed) {
        printBtn.disabled = false;
        printBtn.textContent = '🖨️ Cetak Sekarang';
      }
    }
  };

  try {
    const res = await renderDocModelToVectorPdf(docModel, {
      outputType: 'blob',
      paperSize: paperSize || opts?.paperSize || 'a4',
      orientation: orientation || opts?.orientation || 'portrait',
      margins: margins || opts?.margins,
      fontFamily: fontFamily || opts?.fontFamily,
      fontSize: fontSize || opts?.fontSize,
      lineHeight: lineHeight || opts?.lineSpacing || opts?.lineHeight,
      pageNumberPosition: pageNumberPosition || (opts?.pageNumbering?.enabled ? (opts.pageNumbering.position || 'bottom-center') : opts?.pageNumberPosition),
      headerFooter: headerFooter || opts?.headerFooter,
      watermark: watermark || opts?.watermark,
      qrDataUrl: mode === 'qr' ? qrDataUrl : '',
      qrPlacement: mode === 'qr' ? effectivePlacement : null,
      signatureMode: mode,
      signerRole,
      signerName,
      schoolProfile: school
    });
    if (closed) return;
    pdfBlob = res.data;
    const rawBytes = new Uint8Array(await pdfBlob.arrayBuffer());
    const pdfjs = await getPreviewPdfJsLib();
    pdfDoc = await pdfjs.getDocument({ data: rawBytes, isEvalSupported: false }).promise;
    if (closed) {
      pdfDoc.destroy().catch(() => {});
      return;
    }
    totalPages = Math.max(1, pdfDoc.numPages || 1);
    currentPage = 1;
    downloadBtn.disabled = false;
    printBtn.disabled = false;
    await renderPreviewPages();
  } catch (err) {
    if (!closed) {
      bodyEl.innerHTML = `<div class="vpdf-loading-state is-error">Gagal memuat Pratinjau PDF Vektor: ${escPrintHtml(err?.message || String(err))}</div>`;
    }
  }
}

/**
 * Temporarily inject floating QR code onto the live canvas paper sheet(s) right before window.print(),
 * without reflowing text/tables or causing blank overflow pages, and restore exact canvas state after printing.
 * Mendukung mode `useVectorPdf: true` untuk mencetak melalui PDF Vektor Murni (presisi setara MS Word).
 */
export function printWithTemporaryQrOverlay({
  mode = 'manual', // 'qr' | 'manual'
  useVectorPdf = false,
  pageSheetEls = null,
  qrPlacement = null,
  docModel = null,
  standardHolderEl = null,
  qrDataUrl = '',
  signerRole = 'kepala_sekolah',
  principalName = '',
  signerName = '',
  school = null,
  paperSize,
  orientation,
  margins,
  fontFamily,
  fontSize,
  lineHeight,
  pageNumberPosition,
  headerFooter = null,
  watermark = null,
  onAfterPrint = null
} = {}) {
  const opts = typeof store?.getLetterOptions === 'function' ? store.getLetterOptions() : {};

  if (useVectorPdf && docModel && Array.isArray(docModel.blocks) && docModel.blocks.length > 0) {
    const effectivePlacement = resolveEffectiveVectorQrPlacement({
      mode,
      qrDataUrl,
      qrPlacement,
      docModel,
      pageSheetEls,
      school
    });
    printDocModelAsVectorPdf({
      docModel,
      mode,
      qrDataUrl,
      qrPlacement: effectivePlacement,
      signerRole,
      signerName,
      school,
      paperSize: paperSize || opts?.paperSize || 'a4',
      orientation: orientation || opts?.orientation || 'portrait',
      margins: margins || opts?.margins,
      fontFamily: fontFamily || opts?.fontFamily,
      fontSize: fontSize || opts?.fontSize,
      lineHeight: lineHeight || opts?.lineSpacing || opts?.lineHeight,
      pageNumberPosition: pageNumberPosition || (opts?.pageNumbering?.enabled ? (opts.pageNumbering.position || 'bottom-center') : opts?.pageNumberPosition),
      headerFooter: headerFooter || opts?.headerFooter,
      watermark: watermark || opts?.watermark,
      onAfterPrint
    }).then((ok) => {
      if (!ok) {
        // Fallback otomatis ke window.print() yang sudah aman (SVG vector strokes)
        printWithTemporaryQrOverlay({
          mode,
          useVectorPdf: false,
          pageSheetEls,
          qrPlacement,
          docModel,
          standardHolderEl,
          qrDataUrl,
          signerRole,
          principalName,
          signerName,
          school,
          paperSize,
          orientation,
          margins,
          fontFamily,
          fontSize,
          lineHeight,
          pageNumberPosition,
          headerFooter: headerFooter || opts?.headerFooter,
          watermark: watermark || opts?.watermark,
          onAfterPrint
        });
      }
    });
    return;
  }

  const restoreCallbacks = [];
  const sheets = Array.isArray(pageSheetEls) ? pageSheetEls.filter(Boolean) : [];
  const dims = computePrintableDimsMm({
    paperSize: paperSize || opts?.paperSize || 'a4',
    orientation: orientation || opts?.orientation || 'portrait',
    margins: margins || opts?.margins
  });

  if (sheets.length > 0) {
    const stages = sheets.map((sheet, idx) => {
      const prevPrintable = sheet.style.getPropertyValue('--printable-h-mm');
      sheet.style.setProperty('--printable-h-mm', `${dims.printableHeightMm}mm`);
      let stage = sheet.querySelector(':scope > .floating-qr-stage');
      let createdTemp = false;
      if (!stage) {
        stage = document.createElement('div');
        stage.className = 'floating-qr-stage';
        stage.dataset.qrPage = String(idx);
        sheet.appendChild(stage);
        createdTemp = true;
      }
      const prevHtml = stage.innerHTML;
      restoreCallbacks.push(() => {
        if (prevPrintable) sheet.style.setProperty('--printable-h-mm', prevPrintable);
        else sheet.style.removeProperty('--printable-h-mm');
        if (createdTemp) stage.remove();
        else stage.innerHTML = prevHtml;
      });
      return stage;
    });

    if (mode === 'qr' && qrDataUrl) {
      let effectivePlacement = qrPlacement
        ? normalizeQrPlacement(qrPlacement, stages.length)
        : findPreferredSignatureQrPlacement(docModel, stages.length);
      if (!qrPlacement?.customPositioned) {
        effectivePlacement = calibratePlacementFromDom(stages, effectivePlacement, effectivePlacement.sizePx);
      }

      const floatingHtml = buildFloatingQrElementHtml({
        qrDataUrl,
        placement: effectivePlacement,
        signerRole,
        principalName,
        signerName,
        school: school || {},
        interactive: false,
        pageCount: stages.length
      });

      stages.forEach((stage, idx) => {
        stage.innerHTML = idx === effectivePlacement.pageIndex ? floatingHtml : '';
      });
    } else {
      // Mode manual TTD pulpen: pastikan barcode tersembunyi bersih saat dicetak
      stages.forEach((stage) => {
        stage.innerHTML = '';
      });
    }
  } else if (mode === 'qr' && qrDataUrl && standardHolderEl) {
    const qrHtml = buildPrintQrBoxHtml({
      qrDataUrl,
      signerRole,
      principalName,
      signerName,
      school
    });
    const prevHtml = standardHolderEl.innerHTML;
    const hadActive = standardHolderEl.classList.contains('has-qr-print');
    standardHolderEl.innerHTML = qrHtml;
    standardHolderEl.classList.add('has-qr-print');
    restoreCallbacks.push(() => {
      standardHolderEl.innerHTML = prevHtml;
      if (!hadActive) standardHolderEl.classList.remove('has-qr-print');
    });
  }

  runSafeWindowPrint({
    paperSize,
    orientation,
    margins,
    onAfterPrint: () => {
      for (const fn of restoreCallbacks) fn();
      if (typeof onAfterPrint === 'function') onAfterPrint();
    }
  });
}

/**
 * Helper terpadu untuk mencatat surat keluar sebagai antrean ACC Kepala Sekolah
 * (ketika TU belum diberi izin delegasi pengesahan oleh Kepala Sekolah).
 */
export function base64ToPdfBlob(base64 = '') {
  const clean = String(base64 || '').replace(/^data:[^;]+;base64,/i, '').trim();
  if (!clean) return null;
  const binStr = atob(clean);
  const bytes = new Uint8Array(binStr.length);
  for (let i = 0; i < binStr.length; i += 1) {
    bytes[i] = binStr.charCodeAt(i);
  }
  return new Blob([bytes], { type: 'application/pdf' });
}

export async function printPdfBase64Direct(base64 = '', { onAfterPrint = null } = {}) {
  const blob = base64ToPdfBlob(base64);
  if (!blob) return false;
  return printVectorPdfBlob(blob, { onAfterPrint });
}

export async function renderPdfBase64ToCanvasGallery(pdfBase64, mountEl, { pageCountHint = 1, sizeBytes = 0 } = {}) {
  if (!mountEl || !pdfBase64) return false;
  const blob = base64ToPdfBlob(pdfBase64);
  if (!blob) return false;
  const rawBytes = new Uint8Array(await blob.arrayBuffer());
  const pdfjs = await getPreviewPdfJsLib();
  const pdfDoc = await pdfjs.getDocument({ data: rawBytes, isEvalSupported: false }).promise;
  const numPages = Math.max(1, Number(pdfDoc.numPages || pageCountHint) || 1);
  const kb = Math.max(1, Math.round((Number(sizeBytes) || rawBytes.byteLength) / 1024));

  mountEl.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;padding:9px 14px;background:#eef2ff;border:1px solid #c7d2fe;border-radius:8px;margin-bottom:14px;">
      <div style="font-size:12.5px;color:#312e81;font-weight:700;">🔒 Arsip PDF Vektor 1:1 (Terkunci Anti-Rusak) • ${numPages} Halaman (${kb} KB)</div>
      <div style="font-size:11.5px;color:#4338ca;">Dirender langsung dari file PDF resmi — tata letak &amp; Barcode QR 100% persis hasil cetak.</div>
    </div>
    <div id="frozen-pdf-pages-stack" style="display:flex;flex-direction:column;align-items:center;gap:16px;"></div>
  `;
  const stack = mountEl.querySelector('#frozen-pdf-pages-stack');
  const availW = Math.max(300, (mountEl.clientWidth || 720) - 48);
  const dpr = Math.min(2, window.devicePixelRatio || 1);

  try {
    for (let p = 1; p <= numPages; p += 1) {
      const page = await pdfDoc.getPage(p);
      const baseVp = page.getViewport({ scale: 1 });
      const fitScale = Math.min(1.45, Math.max(0.5, availW / Math.max(1, baseVp.width)));
      const cssVp = page.getViewport({ scale: fitScale });
      const renderVp = page.getViewport({ scale: fitScale * dpr });

      const card = document.createElement('div');
      card.className = 'vpdf-page-card';
      card.style.margin = '0 auto';
      const cap = document.createElement('div');
      cap.className = 'vpdf-page-caption';
      cap.textContent = `Halaman ${p} dari ${numPages} • PDF 1:1`;
      const canvas = document.createElement('canvas');
      canvas.className = 'vpdf-page-canvas';
      canvas.width = Math.ceil(renderVp.width);
      canvas.height = Math.ceil(renderVp.height);
      canvas.style.width = `${Math.round(cssVp.width)}px`;
      canvas.style.height = `${Math.round(cssVp.height)}px`;
      const ctx = canvas.getContext('2d');
      await page.render({ canvasContext: ctx, viewport: renderVp }).promise;
      card.appendChild(cap);
      card.appendChild(canvas);
      stack.appendChild(card);
    }
  } finally {
    pdfDoc.destroy().catch(() => {});
  }
  return true;
}

export async function requestAccForOutgoing({
  entryBase,
  school,
  requestedSignerRole = 'kepala_sekolah',
  archiveFormat = 'pdf',
  preferredQrSizePx = null,
  requestNote = '',
  syncActiveDocMode = 'standard',
  clearAfterSave = false,
  skipPreFlightCheck = false
} = {}) {
  const stNow = store.getState();
  const effectiveSchool = school || store.getEffectiveSchoolForDocument(entryBase?.document) || stNow.schoolProfile || {};
  const cloudUnitOverride = canSwitchUnits(stNow.authUser) ? (effectiveSchool?.unitId || '') : '';
  const signerInfo = buildSignerSelectionInfo(effectiveSchool, requestedSignerRole);
  const authToken = getStoredAuthToken();

  const desiredQrSizePx = Number.isFinite(Number(preferredQrSizePx)) && Number(preferredQrSizePx) > 0
    ? clampOutgoingQrSizePx(preferredQrSizePx, 94)
    : clampOutgoingQrSizePx(entryBase?.qrPlacement?.sizePx || getSavedOutgoingQrSizePx(94), 94);
  const workingEntry = { ...entryBase };
  if (workingEntry.document) {
    const basePlacement = workingEntry.qrPlacement || workingEntry.document.qrPlacement || findPreferredSignatureQrPlacement(workingEntry.document, 1, effectiveSchool);
    const sizedPlacement = normalizeQrPlacement({ ...basePlacement, sizePx: desiredQrSizePx }, 1);
    workingEntry.qrPlacement = sizedPlacement;
    workingEntry.document = { ...workingEntry.document, qrPlacement: sizedPlacement };
  }

  if (!skipPreFlightCheck && typeof document !== 'undefined') {
    const preFlight = runDocumentPreFlightCheck({
      entryBase,
      docModel: entryBase?.document || null,
      school: effectiveSchool
    });
    if (!preFlight.ok) {
      const proceed = await confirmPreFlightModal({
        findings: preFlight.findings,
        actionLabel: 'Ajukan ACC Kepala Sekolah'
      });
      if (!proceed) {
        const cancelErr = new Error('Pengajuan ACC ditunda agar Anda dapat melengkapi dokumen terlebih dahulu.');
        cancelErr.isPreFlightCancelled = true;
        throw cancelErr;
      }
    }
  }

  let docxBase64 = '';
  if (authToken && workingEntry?.document && typeof window !== 'undefined') {
    try {
      const manualDoc = applySignatureModeToDocModel(workingEntry.document, { mode: 'manual' });
      const blob = await renderDocx(manualDoc, 'blob');
      docxBase64 = await blobToBase64(blob);
    } catch {}
  }

  const pendingEntry = {
    ...workingEntry,
    archiveFormat: archiveFormat === 'pdf' ? 'pdf' : 'docx',
    signerRole: signerInfo.signerRole,
    signerTitle: signerInfo.signerTitle,
    signerName: signerInfo.signerName,
    signerNip: signerInfo.signerNip,
    signerRank: signerInfo.signerRank,
    isVerifiedSah: false,
    verificationStatus: 'pending_acc',
    accStatus: 'pending'
  };

  if (authToken) {
    const cloudSave = await recordOutgoingCloud({
      authorizeSah: false,
      requestAcc: true,
      archiveFormat: archiveFormat === 'pdf' ? 'pdf' : 'docx',
      signerRole: signerInfo.signerRole,
      requestNote,
      docxBase64,
      entry: {
        ...pendingEntry,
        documentSnapshot: workingEntry.document || null
      }
    }, cloudUnitOverride);

    if (!cloudSave.ok || !cloudSave.item) {
      throw new Error(cloudSave.error || 'Gagal mengirim pengajuan ACC ke Kepala Sekolah.');
    }

    const recorded = store.upsertOutgoingLetterFromCloud(cloudSave.item);
    if (cloudSave.syncRev && (!cloudUnitOverride || cloudUnitOverride === store.getActiveUnitId())) {
      setLastKnownSyncRev(cloudSave.syncRev);
    }

    if (clearAfterSave) {
      store.syncActiveDocumentNumberToNextOutgoing(true);
    } else if (syncActiveDocMode) {
      store.setActiveDocumentVerification({
        outgoingId: recorded.id,
        isVerifiedSah: false,
        verificationStatus: 'pending_acc',
        accStatus: 'pending',
        signerRole: recorded.signerRole,
        roleLabel: signerInfo.roleLabel,
        signerTitle: recorded.signerTitle,
        signerName: recorded.signerName,
        nomorSurat: recorded.nomorSurat
      }, syncActiveDocMode);
    }

    return { recorded, cloudResult: cloudSave };
  }

  const recorded = store.addOutgoingLetter({
    ...pendingEntry,
    cloudSynced: false,
    skipAutoAdvanceNumber: !clearAfterSave
  });
  return { recorded, cloudResult: { ok: false, skipped: true } };
}

/**
 * Menerbitkan Barcode QR BARU (Refresh/Ganti QR) untuk surat yang sudah muncul QR-nya di kanvas.
 * QR lama otomatis dinonaktifkan (revoked) di server, sedangkan isi surat & nomor urut disinkronkan.
 */
export async function refreshActiveCanvasQr({
  entryBase,
  school,
  existingVerification = null,
  existingPlacement = null,
  syncActiveDocMode = 'smart'
} = {}) {
  const st = store.getState();
  const effectiveSchool = school || store.getEffectiveSchoolForDocument(entryBase?.document) || st.schoolProfile || {};
  const effectiveRole = existingVerification?.signerRole
    || resolveDefaultAllowedSignerRole(st.authUser, st.authPermissions);
  const roleCheck = canSignWithRole(st.authUser, st.authPermissions, effectiveRole);
  if (!roleCheck.allowed) {
    showToast(roleCheck.reason || 'Anda tidak memiliki izin langsung untuk memperbarui QR pejabat ini (ajukan via Sahkan / Antrean ACC).', 'warning');
    return null;
  }

  if (typeof document !== 'undefined') {
    const preFlight = runDocumentPreFlightCheck({
      entryBase,
      docModel: entryBase?.document || null,
      school: effectiveSchool
    });
    if (!preFlight.ok) {
      const proceed = await confirmPreFlightModal({
        findings: preFlight.findings,
        actionLabel: 'Ganti Barcode QR Baru'
      });
      if (!proceed) return null;
    }
  }

  const payload = buildVerificationPayload({
    entry: {
      ...entryBase,
      nomorSurat: existingVerification?.nomorSurat || entryBase?.nomorSurat
    },
    school: effectiveSchool,
    signerRole: effectiveRole
  });
  const qrDataUrl = generateQrPngDataUrl(payload.verificationUrl);
  const signerInfo = buildSignerSelectionInfo(effectiveSchool, effectiveRole);
  const cloudUnitOverride = canSwitchUnits(st.authUser) ? (effectiveSchool?.unitId || '') : '';
  const authToken = getStoredAuthToken();
  const outId = existingVerification?.outgoingId || '';

  if (authToken && outId) {
    showToast('Membuat Barcode QR baru & menonaktifkan QR lama...', 'info');
    const res = await replaceOutgoingQrCloud({
      outgoingId: outId,
      signerRole: effectiveRole,
      nomorSurat: payload.nomorSurat,
      title: entryBase?.title,
      perihal: entryBase?.perihal,
      recipientName: entryBase?.recipientName,
      tanggalSurat: entryBase?.tanggalSurat,
      qrDataUrl,
      qrPlacement: existingPlacement || entryBase?.qrPlacement || null,
      documentSnapshot: entryBase?.document || null,
      smartPagesSnapshot: entryBase?.smartPagesSnapshot || null,
      verificationPayload: payload,
      schoolProfile: effectiveSchool
    }, cloudUnitOverride);

    if (!res?.ok || !res.item) {
      showToast(res?.error || 'Gagal mengganti Barcode QR baru di server.', 'error');
      return null;
    }
    const recorded = store.upsertOutgoingLetterFromCloud(res.item);
    if (res.syncRev && (!cloudUnitOverride || cloudUnitOverride === store.getActiveUnitId())) {
      setLastKnownSyncRev(res.syncRev);
    }
    const nextVerif = {
      outgoingId: recorded.id,
      isVerifiedSah: true,
      verificationStatus: 'sah',
      verificationId: recorded.verificationId || payload.verificationId,
      verificationUrl: recorded.verificationUrl || payload.verificationUrl,
      qrDataUrl,
      manageToken: recorded.manageToken || payload.manageToken,
      signerRole: recorded.signerRole || effectiveRole,
      roleLabel: signerInfo.roleLabel,
      signerTitle: recorded.signerTitle || payload.signerTitle,
      signerName: recorded.signerName || payload.signerName,
      signerNip: recorded.signerNip ?? payload.signerNip,
      signerRank: recorded.signerRank || payload.signerRank,
      verificationStatement: recorded.verificationStatement || payload.verificationStatement,
      nomorSurat: recorded.nomorSurat,
      cloudSynced: true
    };
    store.setActiveDocumentVerification(nextVerif, syncActiveDocMode);
    if (existingPlacement) store.setActiveQrPlacement(existingPlacement, syncActiveDocMode);
    showToast('🔄 Barcode QR baru berhasil dibuat! QR lama sudah tidak berlaku.', 'success');
    return nextVerif;
  }

  let cloudSynced = false;
  if (authToken && !outId) {
    if (existingVerification?.verificationId) {
      try {
        await deleteOutgoingCloud('', {
          unitId: cloudUnitOverride,
          verificationId: existingVerification.verificationId,
          fromQrDelete: true
        });
      } catch {}
    }
    try {
      const regRes = await registerVerificationInCloud(payload);
      cloudSynced = Boolean(regRes?.ok);
    } catch {}
  }

  const nextVerif = {
    outgoingId: outId || '',
    isVerifiedSah: true,
    verificationStatus: 'sah',
    verificationId: payload.verificationId,
    verificationUrl: payload.verificationUrl,
    qrDataUrl,
    manageToken: payload.manageToken,
    signerRole: payload.signerRole,
    roleLabel: signerInfo.roleLabel,
    signerTitle: payload.signerTitle,
    signerName: payload.signerName,
    signerNip: payload.signerNip,
    signerRank: payload.signerRank,
    verificationStatement: payload.verificationStatement,
    nomorSurat: payload.nomorSurat,
    cloudSynced
  };
  store.setActiveDocumentVerification(nextVerif, syncActiveDocMode);
  if (existingPlacement) store.setActiveQrPlacement(existingPlacement, syncActiveDocMode);
  showToast(
    cloudSynced
      ? '🔄 Barcode QR kanvas baru berhasil diterbitkan & terdaftar di portal verifikasi!'
      : '🔄 Barcode QR baru dibuat (lokal).',
    'success'
  );
  return nextVerif;
}

/**
 * Menghapus Barcode QR dari kanvas aktif SECARA PENUH beserta data pengesahannya di Surat Keluar & portal verifikasi,
 * sehingga dokumen kembali ke mode draf dan pengesahan / Barcode QR dapat dibuat kembali lagi.
 */
export async function removeActiveCanvasQr({
  existingVerification = null,
  syncActiveDocMode = 'smart'
} = {}) {
  if (typeof window !== 'undefined' && typeof window.confirm === 'function') {
    const ok = window.confirm(
      'Hapus Barcode QR beserta data pengesahannya?\n\nBarcode QR pada kanvas dan catatan pengesahan di Surat Keluar & portal verifikasi akan dihapus, dokumen kembali ke status draf, dan pengesahan / QR Code baru dapat dibuat kembali kapan saja.'
    );
    if (!ok) return false;
  }

  const st = store.getState();
  const verId = existingVerification?.verificationId || '';
  const list = st.outgoingLetters || [];
  const matchedItem = list.find(x =>
    (existingVerification?.outgoingId && x.id === existingVerification.outgoingId) ||
    (verId && x.verificationId === verId)
  ) || null;
  const resolvedOutId = existingVerification?.outgoingId || matchedItem?.id || '';
  const authToken = getStoredAuthToken();
  const cloudUnitOverride = canSwitchUnits(st.authUser)
    ? (matchedItem?.unitId || store.getEffectiveSchoolForDocument(syncActiveDocMode === 'smart' ? st.smartDocument : st.document)?.unitId || '')
    : '';
  let deletedFromCloud = false;

  if (authToken && (resolvedOutId || verId)) {
    const checkItem = matchedItem || { signerRole: existingVerification?.signerRole };
    const hasDeleteOrRevokeRight = canRevokeOutgoingItem(st.authUser, st.authPermissions, checkItem)
      || st.authUser?.role === 'admin'
      || st.authUser?.role === 'kepsek'
      || (st.authUser?.role === 'tu' && st.authPermissions?.allowTuDeleteOutgoing === true);
    if (!hasDeleteOrRevokeRight) {
      showToast('Anda tidak memiliki izin menghapus Barcode QR & data pengesahan pejabat ini.', 'warning');
      return false;
    }

    const delRes = await deleteOutgoingCloud(resolvedOutId, {
      unitId: cloudUnitOverride,
      verificationId: verId,
      fromQrDelete: true
    });
    if (delRes?.forbidden) {
      showToast(delRes.error || 'Anda tidak memiliki izin menghapus data pengesahan surat ini.', 'error');
      return false;
    }
    if (!delRes?.ok && delRes?.status !== 404) {
      showToast(delRes?.error || 'Gagal menghapus data pengesahan dari server cloud. Coba ulangi saat koneksi stabil.', 'error');
      return false;
    }
    if (delRes?.syncRev) setLastKnownSyncRev(delRes.syncRev);
    deletedFromCloud = Boolean(delRes?.ok);
  }

  if (resolvedOutId) {
    store.removeOutgoingLetter(resolvedOutId);
  } else if (verId) {
    const byVer = (store.getOutgoingLetters() || []).find(x => x.verificationId === verId);
    if (byVer?.id) store.removeOutgoingLetter(byVer.id);
  }

  store.setActiveDocumentVerification(null, syncActiveDocMode);
  store.setActiveQrPlacement(null, syncActiveDocMode);

  if (syncActiveDocMode !== 'smart' && st.document && Array.isArray(st.document.blocks)) {
    const hasInlineQr = st.document.blocks.some(b =>
      b?.type === 'letterSignature' && (b.signatureMode === 'qr' || b.qrImage || b.verificationUrl)
    );
    if (hasInlineQr) {
      const cleanedDoc = {
        ...st.document,
        verification: null,
        qrPlacement: null,
        blocks: st.document.blocks.map(b => {
          if (b?.type !== 'letterSignature') return b;
          const nextBlk = { ...b };
          delete nextBlk.signatureMode;
          delete nextBlk.qrImage;
          delete nextBlk.qrCaption;
          delete nextBlk.verificationUrl;
          return nextBlk;
        })
      };
      store.setState({ document: cleanedDoc }, false);
    }
  }

  showToast(
    deletedFromCloud
      ? '🗑️ Barcode QR & data pengesahan dihapus dari Surat Keluar dan verifikasi publik. Silakan edit dan tekan "Sahkan Dokumen" lagi kapan saja.'
      : '🗑️ Barcode QR & data pengesahan lokal dihapus. Anda dapat membuat pengesahan / QR baru lagi kapan saja.',
    'success'
  );
  return true;
}

export function openPrintSignatureChoiceModal({
  actionType = 'print', // 'print' | 'docx'
  isVerifiedSah = false,
  isRevoked = false,
  isPendingAcc = false,
  isRejectedAcc = false,
  rejectedReason = '',
  nomorSurat = '-',
  title = 'SURAT DINAS',
  qrDataUrl = '',
  defaultSignerRole = 'kepala_sekolah',
  signerLabel = 'Kepala Sekolah',
  signerName = '',
  school = null,
  onChooseQr,
  onChooseManual,
  onAuthorizeAndQr,
  onRequestAcc
} = {}) {
  document.getElementById('modal-print-signature-choice')?.remove();

  const verbLabel = actionType === 'docx' ? 'Unduh .docx' : 'Cetak / PDF';
  const canUseQrDirectly = Boolean(isVerifiedSah) && !isRevoked && Boolean(qrDataUrl);
  const stNow = store.getState();
  const canRequestAccRole = typeof onRequestAcc === 'function' && stNow.authUser?.role === 'tu' && Boolean(getStoredAuthToken());

  const overlay = document.createElement('div');
  overlay.id = 'modal-print-signature-choice';
  overlay.className = 'modal-overlay';

  overlay.innerHTML = `
    <div class="modal-card modal-card-choice" style="max-width: 610px; width: calc(100% - 24px);">
      <div class="modal-header" style="display: flex; align-items: center; justify-content: space-between; border-bottom: 1px solid #e2e8f0; padding-bottom: 12px; margin-bottom: 14px;">
        <div>
          <h3 style="margin: 0; font-size: 16px; color: #0f172a; display: flex; align-items: center; gap: 8px;">
            <span>${actionType === 'docx' ? '📥' : '🖨️'}</span>
            <span>Pilih Mode Tanda Tangan (${escPrintHtml(verbLabel)})</span>
          </h3>
          <p style="margin: 4px 0 0 0; font-size: 11.5px; color: #64748b;">
            <strong>${escPrintHtml(title)}</strong> • Nomor: <span style="font-family: monospace;">${escPrintHtml(nomorSurat)}</span>
          </p>
        </div>
        <button type="button" class="btn-icon-ghost" id="btn-close-print-choice" title="Tutup">✕</button>
      </div>

      ${isRevoked ? `
        <div class="choice-status-banner choice-banner-danger">
          <strong>⛔ Pengesahan Surat Ini Telah Dicabut</strong>
          <span>Barcode QR tidak aktif selama surat dalam status dicabut. Anda hanya dapat mencetak dengan ruang tanda tangan manual, atau sahkan ulang di menu Surat Keluar.</span>
        </div>
      ` : canUseQrDirectly ? `
        <div class="choice-status-banner choice-banner-sah">
          <strong>✓ Status Dokumen: SUDAH DINYATAKAN SAH</strong>
          <span>Disahkan atas nama <strong>${escPrintHtml(signerLabel)}</strong>${signerName ? ` (${escPrintHtml(signerName)})` : ''}. Pilih apakah ingin menampilkan Barcode QR atau dikosongkan untuk TTD pulpen.</span>
        </div>
      ` : isPendingAcc ? `
        <div class="choice-status-banner choice-banner-pending">
          <strong style="display:flex;align-items:center;gap:8px;"><span class="acc-live-spinner acc-spinner-sm"></span> Menunggu ACC Kepala Sekolah</strong>
          <span>Surat ini berada dalam antrean ACC Kepala Sekolah. Barcode QR otomatis terbit tanpa refresh begitu di-ACC. Sementara itu Anda tetap bebas menggunakan TTD Manual atau membuat surat lainnya.</span>
        </div>
      ` : isRejectedAcc ? `
        <div class="choice-status-banner choice-banner-danger">
          <strong>❌ Permintaan ACC Ditolak Kepala Sekolah</strong>
          <span>Catatan Kepsek: ${escPrintHtml(rejectedReason || 'Perlu revisi sebelum pengesahan')}. Anda dapat mengajukan ulang permintaan ACC di bawah atau menggunakan TTD Manual.</span>
        </div>
      ` : `
        <div class="choice-status-banner choice-banner-warn">
          <strong>⚠️ Draft Belum Dinyatakan SAH</strong>
          <span>Barcode QR hanya terbit setelah surat dinyatakan <strong>SAH</strong>. ${canRequestAccRole ? 'Jika memilih Kepala Sekolah tanpa izin delegasi, Anda dapat langsung mengirim permintaan ACC ke Kepala Sekolah.' : 'Anda bisa langsung mengesahkannya di bawah ini atau mencetak kosongan TTD manual.'}</span>
        </div>
      `}

      <div class="choice-options-grid">
        ${canUseQrDirectly ? `
          <div class="choice-option-card choice-option-qr">
            <div class="choice-card-top">
              <div class="choice-qr-thumb">
                <img src="${escPrintHtml(qrDataUrl)}" alt="Preview QR Pengesahan" />
              </div>
              <div>
                <div class="choice-card-badge badge-sah">Pengesahan Digital</div>
                <h4>Pakai Barcode QR Pengesahan</h4>
                <p>QR Code resmi dicetak di pojok tanda tangan (atas nama <strong>${escPrintHtml(signerLabel)}</strong>) agar bisa dipindai kamera HP.</p>
              </div>
            </div>
            <button type="button" id="btn-choice-use-qr" class="btn btn-primary" style="width: 100%; margin-top: 10px;">
              ▣ ${escPrintHtml(verbLabel)} Pakai Barcode QR
            </button>
          </div>
        ` : isPendingAcc ? `
          <div class="choice-option-card choice-option-disabled">
            <div class="choice-card-top">
              <div class="choice-qr-placeholder"><span class="acc-live-spinner"></span></div>
              <div>
                <div class="choice-card-badge badge-pending">Antrean ACC Aktif</div>
                <h4>Menunggu ACC Kepala Sekolah</h4>
                <p>Barcode QR akan aktif otomatis secara real-time di aplikasi segera setelah Kepala Sekolah menekan tombol ACC.</p>
              </div>
            </div>
          </div>
        ` : !isRevoked && typeof onAuthorizeAndQr === 'function' ? `
          <div class="choice-option-card choice-option-qr">
            <div class="choice-card-top">
              <div class="choice-qr-placeholder">QR</div>
              <div>
                <div class="choice-card-badge badge-pending">Perlu Pengesahan SAH</div>
                <h4>Sahkan / Minta ACC Barcode QR</h4>
                <p>Mencatat ke Surat Keluar serta langsung menerbitkan Barcode QR atau mengajukan ke Antrean ACC Kepala Sekolah.</p>
              </div>
            </div>
            <div style="margin-top: 10px;">
              <label style="display: block; font-size: 11px; font-weight: 700; color: #334155; margin-bottom: 5px;">
                Pernyataan Pengesahan Atas Nama:
              </label>
              <select id="choice-authorize-role" class="form-control" style="font-size: 12px; height: 34px;">
                ${(() => {
                  const opts = getSelectableSignerRoles(stNow.authUser, stNow.authPermissions, SIGNER_ROLE_OPTIONS);
                  const defRole = resolveDefaultAllowedSignerRole(stNow.authUser, stNow.authPermissions, defaultSignerRole);
                  const effectiveChoiceSchool = school || store.getEffectiveSchoolForDocument() || stNow.schoolProfile || {};
                  return opts.map(opt => {
                    const rolePreviewInfo = buildSignerSelectionInfo(effectiveChoiceSchool, opt.id);
                    const allowOpt = opt.allowed || canRequestAccRole;
                    const reqAcc = !opt.allowed && canRequestAccRole ? '1' : '0';
                    const optText = opt.allowed
                      ? `${opt.label} (${rolePreviewInfo.signerName}) ${opt.delegated ? '(Izin Delegasi Aktif)' : ''}`
                      : (canRequestAccRole
                          ? `${opt.label} (${rolePreviewInfo.signerName}) 📨 Minta ACC`
                          : `${opt.label} (${rolePreviewInfo.signerName}) 🔒 Perlu Izin`);
                    return `<option value="${escPrintHtml(opt.id)}" data-requires-acc="${reqAcc}" ${opt.id === defRole ? 'selected' : ''} ${allowOpt ? '' : 'disabled'}>${escPrintHtml(optText)}</option>`;
                  }).join('');
                })()}
              </select>
            </div>
            <button type="button" id="btn-choice-authorize-qr" class="btn btn-primary" style="width: 100%; margin-top: 10px;">
              🛡️ Sahkan &amp; ${escPrintHtml(verbLabel)} Pakai Barcode QR
            </button>
          </div>
        ` : `
          <div class="choice-option-card choice-option-disabled">
            <div class="choice-card-top">
              <div class="choice-qr-placeholder">⛔</div>
              <div>
                <div class="choice-card-badge badge-revoked">QR Dinonaktifkan</div>
                <h4>Barcode QR Tidak Tersedia</h4>
                <p>Status surat saat ini tidak sah / dicabut. Gunakan opsi TTD manual atau sahkan ulang surat terlebih dahulu.</p>
              </div>
            </div>
          </div>
        `}

        <div class="choice-option-card choice-option-manual">
          <div class="choice-card-top">
            <div class="choice-manual-preview">
              <span>Area TTD</span>
              <span class="choice-pen-line">____________</span>
            </div>
            <div>
              <div class="choice-card-badge badge-manual">Tanda Tangan Basah</div>
              <h4>Kosongan TTD Manual (Pulpen)</h4>
              <p>Ruang tanda tangan tetap dikosongkan tanpa QR agar Kepala Sekolah / TU dapat tanda tangan &amp; stempel basah dengan pulpen.</p>
            </div>
          </div>
          <button type="button" id="btn-choice-manual-sign" class="btn btn-secondary" style="width: 100%; margin-top: 10px; border: 1px solid #cbd5e1; background: #fff; color: #0f172a;">
            ✍️ ${escPrintHtml(verbLabel)} Kosongan TTD Manual
          </button>
        </div>
      </div>

      <div style="display: flex; justify-content: flex-end; margin-top: 14px; border-top: 1px solid #e2e8f0; padding-top: 10px;">
        <button type="button" id="btn-cancel-print-choice" class="btn btn-secondary" style="font-size: 12px;">Batal</button>
      </div>
    </div>
  `;

  document.body.appendChild(overlay);

  const cleanup = () => {
    window.removeEventListener('keydown', onKeyDown);
    overlay.remove();
  };

  const onKeyDown = (e) => {
    if (e.key === 'Escape') cleanup();
  };
  window.addEventListener('keydown', onKeyDown);

  overlay.addEventListener('click', (e) => {
    if (e.target === overlay) cleanup();
  });
  overlay.querySelector('#btn-close-print-choice').onclick = cleanup;
  overlay.querySelector('#btn-cancel-print-choice').onclick = cleanup;

  const btnQr = overlay.querySelector('#btn-choice-use-qr');
  if (btnQr) {
    btnQr.onclick = async () => {
      cleanup();
      if (typeof onChooseQr === 'function') await onChooseQr();
    };
  }

  const roleSelectEl = overlay.querySelector('#choice-authorize-role');
  const btnAuthQr = overlay.querySelector('#btn-choice-authorize-qr');
  if (btnAuthQr) {
    const syncAuthBtnState = () => {
      const selectedOpt = roleSelectEl?.options?.[roleSelectEl.selectedIndex];
      const requiresAcc = selectedOpt?.dataset?.requiresAcc === '1';
      btnAuthQr.textContent = requiresAcc
        ? '📨 Ajukan Minta ACC Kepala Sekolah'
        : `🛡️ Sahkan & ${verbLabel} Pakai Barcode QR`;
    };
    roleSelectEl?.addEventListener('change', syncAuthBtnState);
    syncAuthBtnState();

    btnAuthQr.onclick = async () => {
      const selectedOpt = roleSelectEl?.options?.[roleSelectEl.selectedIndex];
      const selectedRole = roleSelectEl?.value || 'kepala_sekolah';
      const requiresAcc = selectedOpt?.dataset?.requiresAcc === '1';
      btnAuthQr.disabled = true;
      btnAuthQr.textContent = requiresAcc
        ? 'Mengirim permintaan ACC ke Kepala Sekolah...'
        : 'Menyimpan pengesahan & membuat QR...';
      try {
        if (requiresAcc && typeof onRequestAcc === 'function') {
          await onRequestAcc(selectedRole);
        } else if (typeof onAuthorizeAndQr === 'function') {
          await onAuthorizeAndQr(selectedRole);
        }
      } finally {
        cleanup();
      }
    };
  }

  const btnManual = overlay.querySelector('#btn-choice-manual-sign');
  if (btnManual) {
    btnManual.onclick = async () => {
      cleanup();
      if (typeof onChooseManual === 'function') await onChooseManual();
    };
  }
}
