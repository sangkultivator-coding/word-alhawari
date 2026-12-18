/**
 * workspaceShellHelper.js - Komponen Reusable Enterprise Editor Shell
 * Menyediakan:
 * 1. Persisted drag-to-resize & collapse/expand untuk Document Navigation Panel & AI Copilot Panel
 * 2. Horizontal & Vertical CM Rulers akurat mengikuti ukuran kertas, margin, orientasi, dan zoom
 * 3. Contextual Floating Selection Toolbar saat teks diseleksi di kanvas
 * 4. Ribbon Collapse/Expand & Focus Mode & Fullscreen Editing
 * 5. Sinkronisasi nama dokumen aktif & status autosave dengan Application Header
 * 6. Ekstraksi outline/heading dokumen untuk tab Struktur di panel Navigasi
 */

import { uiIcon } from './icons.js';

const STORAGE_KEYS = {
  navWidth: 'docbuilder_ui_nav_width_v1',
  navCollapsed: 'docbuilder_ui_nav_collapsed_v1',
  copilotWidth: 'docbuilder_ui_copilot_width_v1',
  copilotPinned: 'docbuilder_ui_copilot_pinned_v1',
  ribbonCollapsed: 'docbuilder_ui_ribbon_collapsed_v1'
};

function safeReadStorage(key, fallback = null) {
  try {
    const val = localStorage.getItem(key);
    return val === null ? fallback : val;
  } catch {
    return fallback;
  }
}

function safeWriteStorage(key, value) {
  try {
    localStorage.setItem(key, String(value));
  } catch {}
}

export function getPersistedPanelPrefs() {
  const navW = Number(safeReadStorage(STORAGE_KEYS.navWidth, '204'));
  const copilotW = Number(safeReadStorage(STORAGE_KEYS.copilotWidth, '368'));
  return {
    navWidth: Number.isFinite(navW) ? Math.max(168, Math.min(300, navW)) : 204,
    navCollapsed: safeReadStorage(STORAGE_KEYS.navCollapsed, 'false') === 'true',
    copilotWidth: Number.isFinite(copilotW) ? Math.max(310, Math.min(540, copilotW)) : 368,
    copilotPinned: safeReadStorage(STORAGE_KEYS.copilotPinned, 'false') === 'true',
    ribbonCollapsed: safeReadStorage(STORAGE_KEYS.ribbonCollapsed, 'false') === 'true'
  };
}

export function saveNavCollapsed(collapsed) {
  safeWriteStorage(STORAGE_KEYS.navCollapsed, collapsed ? 'true' : 'false');
}

export function saveCopilotPinned(pinned) {
  safeWriteStorage(STORAGE_KEYS.copilotPinned, pinned ? 'true' : 'false');
}

export function saveRibbonCollapsed(collapsed) {
  safeWriteStorage(STORAGE_KEYS.ribbonCollapsed, collapsed ? 'true' : 'false');
}

/**
 * Menghubungkan drag-to-resize handle untuk panel kiri (Navigasi) atau kanan (AI Copilot).
 */
export function attachPanelResizer({
  handleEl,
  panelEl,
  side = 'left', // 'left' | 'right'
  minWidth = 170,
  maxWidth = 320,
  storageKey = STORAGE_KEYS.navWidth,
  onResize = null
}) {
  if (!handleEl || !panelEl) return;
  let dragging = false;
  let startX = 0;
  let startWidth = 0;

  const onPointerMove = (e) => {
    if (!dragging) return;
    const dx = e.clientX - startX;
    const rawNext = side === 'left' ? startWidth + dx : startWidth - dx;
    const maxSafe = Math.min(maxWidth, Math.floor(window.innerWidth * 0.44));
    const clamped = Math.max(minWidth, Math.min(maxSafe, Math.round(rawNext)));
    panelEl.style.width = `${clamped}px`;
    panelEl.style.flexBasis = `${clamped}px`;
    if (typeof onResize === 'function') onResize(clamped);
  };

  const onPointerUp = () => {
    if (!dragging) return;
    dragging = false;
    handleEl.classList.remove('is-dragging');
    document.body.classList.remove('ws-is-resizing');
    window.removeEventListener('pointermove', onPointerMove);
    window.removeEventListener('pointerup', onPointerUp);
    const finalW = Math.round(panelEl.getBoundingClientRect().width);
    if (finalW >= minWidth) {
      safeWriteStorage(storageKey, finalW);
    }
  };

  handleEl.addEventListener('pointerdown', (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    dragging = true;
    startX = e.clientX;
    startWidth = Math.round(panelEl.getBoundingClientRect().width) || minWidth;
    handleEl.classList.add('is-dragging');
    document.body.classList.add('ws-is-resizing');
    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
  });
}

export function getPaperDimensionsCm(paperSize = 'a4', orientation = 'portrait') {
  const p = String(paperSize || 'a4').toLowerCase();
  let w = 21.0;
  let h = 29.7;
  if (p === 'f4') { w = 21.5; h = 33.0; }
  else if (p === 'letter') { w = 21.59; h = 27.94; }
  else if (p === 'legal') { w = 21.59; h = 35.56; }
  if (String(orientation || 'portrait').toLowerCase() === 'landscape') {
    return { widthCm: h, heightCm: w };
  }
  return { widthCm: w, heightCm: h };
}

/**
 * Menyelaraskan lebar & tinggi layout wrapper zoom agar paper + horizontal/vertical ruler
 * tetap sejajar presisi tanpa overlap atau potongan scroll pada zoom 50%–150%.
 */
export function syncZoomedPaperBox({
  zoomBoxEl,
  stackEl,
  paperSize = 'a4',
  orientation = 'portrait',
  zoom = 1
} = {}) {
  if (!zoomBoxEl || !stackEl) return;
  const { widthCm } = getPaperDimensionsCm(paperSize, orientation);
  const baseWidthPx = Math.round(widthCm * 37.795);
  const isTwoPage = stackEl.classList.contains('is-two-page-view');
  const effectiveStackWidthPx = isTwoPage ? (baseWidthPx * 2 + 28) : baseWidthPx;
  const scaledW = Math.round(effectiveStackWidthPx * zoom);
  zoomBoxEl.style.width = `${scaledW}px`;
  stackEl.style.width = `${effectiveStackWidthPx}px`;
  stackEl.style.transformOrigin = 'top left';
  requestAnimationFrame(() => {
    if (!zoomBoxEl.isConnected || !stackEl.isConnected) return;
    const rawH = stackEl.offsetHeight || stackEl.scrollHeight || 0;
    if (rawH > 0) {
      zoomBoxEl.style.minHeight = `${Math.ceil(rawH * zoom)}px`;
    }
  });
}

/**
 * Merender Penggaris Horizontal CM (akurat sesuai kertas, margin kiri/kanan, & zoom)
 * Mendukung drag interaktif untuk Margin Kiri, Margin Kanan, dan Inden Baris Pertama Paragraf.
 */
export function renderHorizontalCmRuler(rulerEl, {
  paperSize = 'a4',
  orientation = 'portrait',
  margins = { left: 2.5, right: 2.0 },
  firstLineIndentCm = 0,
  zoom = 1,
  onChangeMargins = null,
  onChangeFirstLineIndent = null,
  guideHostEl = null
} = {}) {
  if (!rulerEl) return;
  const { widthCm } = getPaperDimensionsCm(paperSize, orientation);
  let leftM = Number(margins?.left ?? 2.5);
  let rightM = Number(margins?.right ?? 2.0);
  let indentCm = Number(firstLineIndentCm ?? 0);
  if (!Number.isFinite(indentCm)) indentCm = 0;

  const zoomPxPerCm = 37.795 * zoom;
  const totalPx = Math.round(widthCm * zoomPxPerCm);
  rulerEl.style.width = `${totalPx}px`;
  rulerEl.classList.toggle('is-interactive', Boolean(onChangeMargins || onChangeFirstLineIndent));

  const ticks = [];
  const totalHalfSteps = Math.floor(widthCm * 2);
  for (let s = 0; s <= totalHalfSteps; s++) {
    const cm = s / 2;
    const pct = (cm / widthCm) * 100;
    const isMajor = s % 2 === 0;
    ticks.push(
      `<span class="wcr-tick ${isMajor ? 'is-major' : ''}" style="left:${pct.toFixed(2)}%;">${isMajor && cm > 0 && cm < widthCm ? `<i>${cm}</i>` : ''}</span>`
    );
  }
  const leftPct = Math.max(2, Math.min(45, (leftM / widthCm) * 100));
  const rightPct = Math.max(2, Math.min(45, (rightM / widthCm) * 100));
  const indentAbsCm = Math.max(0.2, Math.min(widthCm - rightM - 0.5, leftM + indentCm));
  const indentPct = Math.max(1, Math.min(96, (indentAbsCm / widthCm) * 100));

  rulerEl.innerHTML = `
    <div class="wcr-margin-shade is-left" style="width:${leftPct.toFixed(2)}%;" title="Margin Kiri: ${leftM} cm"></div>
    <div class="wcr-margin-shade is-right" style="width:${rightPct.toFixed(2)}%;" title="Margin Kanan: ${rightM} cm"></div>
    ${ticks.join('')}
    <button type="button" class="wcr-marker is-left" data-ruler-handle="left-margin" style="left:${leftPct.toFixed(2)}%;" title="Geser Margin Kiri (${leftM.toFixed(1)} cm)">▲</button>
    <button type="button" class="wcr-indent-marker" data-ruler-handle="first-indent" style="left:${indentPct.toFixed(2)}%;" title="Geser Inden Baris Pertama (${indentCm.toFixed(1)} cm)">▼</button>
    <button type="button" class="wcr-marker is-right" data-ruler-handle="right-margin" style="right:${rightPct.toFixed(2)}%;" title="Geser Margin Kanan (${rightM.toFixed(1)} cm)">▲</button>
  `;

  if (typeof onChangeMargins !== 'function' && typeof onChangeFirstLineIndent !== 'function') {
    return;
  }

  const hostPaperArea =
    guideHostEl ||
    rulerEl.closest('.ws-center-scroll, .smart-canvas-shell, .word-workspace-main')?.querySelector('.ws-paper-zoom-box, .smart-pages-stack, .word-desk') ||
    null;

  const ensureRulerGuideLine = (pctFromLeft, labelText) => {
    if (!hostPaperArea) return;
    if (getComputedStyle(hostPaperArea).position === 'static') {
      hostPaperArea.style.position = 'relative';
    }
    let guide = hostPaperArea.querySelector('.wcr-drag-guide-line');
    if (!guide) {
      guide = document.createElement('div');
      guide.className = 'wcr-drag-guide-line';
      hostPaperArea.appendChild(guide);
    }
    guide.style.left = `${pctFromLeft.toFixed(2)}%`;
    guide.innerHTML = `<span class="wcr-drag-guide-pill">${labelText}</span>`;
  };

  const clearRulerGuideLine = () => {
    hostPaperArea?.querySelectorAll('.wcr-drag-guide-line').forEach(el => el.remove());
  };

  const attachHandleDrag = (handleEl, kind) => {
    if (!handleEl) return;
    handleEl.addEventListener('mousedown', (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      const rulerRect = rulerEl.getBoundingClientRect();
      if (rulerRect.width <= 20) return;

      const shadeLeftEl = rulerEl.querySelector('.wcr-margin-shade.is-left');
      const shadeRightEl = rulerEl.querySelector('.wcr-margin-shade.is-right');
      const indentHandleEl = rulerEl.querySelector('[data-ruler-handle="first-indent"]');
      let committedLeft = leftM;
      let committedRight = rightM;
      let committedIndent = indentCm;
      let moved = false;

      handleEl.classList.add('is-dragging');

      const onMove = (mEv) => {
        moved = true;
        const relX = Math.max(0, Math.min(rulerRect.width, mEv.clientX - rulerRect.left));
        const rawCm = (relX / rulerRect.width) * widthCm;
        const snappedCm = Math.round(rawCm * 10) / 10;

        if (kind === 'left-margin') {
          const maxLeft = Math.max(1, Number((widthCm - committedRight - 4).toFixed(1)));
          committedLeft = Math.max(0.5, Math.min(Math.min(6.5, maxLeft), snappedCm));
          const pct = (committedLeft / widthCm) * 100;
          handleEl.style.left = `${pct.toFixed(2)}%`;
          if (shadeLeftEl) shadeLeftEl.style.width = `${pct.toFixed(2)}%`;
          if (indentHandleEl) {
            const nextIndAbs = Math.max(0.2, committedLeft + committedIndent);
            indentHandleEl.style.left = `${((nextIndAbs / widthCm) * 100).toFixed(2)}%`;
          }
          ensureRulerGuideLine(pct, `Margin Kiri: ${committedLeft.toFixed(1)} cm`);
        } else if (kind === 'right-margin') {
          const fromRightCm = Math.round((widthCm - rawCm) * 10) / 10;
          const maxRight = Math.max(1, Number((widthCm - committedLeft - 4).toFixed(1)));
          committedRight = Math.max(0.5, Math.min(Math.min(6.5, maxRight), fromRightCm));
          const pctRight = (committedRight / widthCm) * 100;
          handleEl.style.right = `${pctRight.toFixed(2)}%`;
          if (shadeRightEl) shadeRightEl.style.width = `${pctRight.toFixed(2)}%`;
          ensureRulerGuideLine(100 - pctRight, `Margin Kanan: ${committedRight.toFixed(1)} cm`);
        } else if (kind === 'first-indent') {
          const maxInd = Math.max(0.5, Number((widthCm - committedLeft - committedRight - 1).toFixed(1)));
          const relIndent = Math.round((rawCm - committedLeft) * 10) / 10;
          committedIndent = Math.max(-1.5, Math.min(Math.min(4.0, maxInd), relIndent));
          const pctAbs = ((committedLeft + committedIndent) / widthCm) * 100;
          handleEl.style.left = `${pctAbs.toFixed(2)}%`;
          ensureRulerGuideLine(pctAbs, `Inden Baris 1: ${committedIndent.toFixed(1)} cm`);
        }
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        handleEl.classList.remove('is-dragging');
        clearRulerGuideLine();
        if (!moved) return;
        leftM = committedLeft;
        rightM = committedRight;
        indentCm = committedIndent;
        if ((kind === 'left-margin' || kind === 'right-margin') && typeof onChangeMargins === 'function') {
          onChangeMargins({ left: committedLeft, right: committedRight });
        } else if (kind === 'first-indent' && typeof onChangeFirstLineIndent === 'function') {
          onChangeFirstLineIndent(committedIndent);
        }
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });
  };

  if (typeof onChangeMargins === 'function') {
    attachHandleDrag(rulerEl.querySelector('[data-ruler-handle="left-margin"]'), 'left-margin');
    attachHandleDrag(rulerEl.querySelector('[data-ruler-handle="right-margin"]'), 'right-margin');
  }
  if (typeof onChangeFirstLineIndent === 'function') {
    attachHandleDrag(rulerEl.querySelector('[data-ruler-handle="first-indent"]'), 'first-indent');
  }
}

/**
 * Merender Penggaris Vertikal CM di samping kertas dokumen
 * Mendukung drag interaktif untuk Margin Atas & Margin Bawah.
 */
export function renderVerticalCmRuler(vRulerEl, {
  paperSize = 'a4',
  orientation = 'portrait',
  margins = { top: 2.0, bottom: 2.0 },
  zoom = 1,
  onChangeVerticalMargins = null,
  guideHostEl = null
} = {}) {
  if (!vRulerEl) return;
  const { heightCm } = getPaperDimensionsCm(paperSize, orientation);
  let topM = Number(margins?.top ?? 2.0);
  let bottomM = Number(margins?.bottom ?? 2.0);
  const zoomPxPerCm = 37.795 * zoom;
  vRulerEl.style.height = `${Math.round(heightCm * zoomPxPerCm)}px`;
  vRulerEl.classList.toggle('is-interactive', typeof onChangeVerticalMargins === 'function');

  const ticks = [];
  const totalHalfSteps = Math.floor(heightCm * 2);
  for (let s = 0; s <= totalHalfSteps; s++) {
    const cm = s / 2;
    const pct = (cm / heightCm) * 100;
    const isMajor = s % 2 === 0;
    ticks.push(
      `<span class="wvr-tick ${isMajor ? 'is-major' : ''}" style="top:${pct.toFixed(2)}%;">${isMajor && cm > 0 && cm < heightCm ? `<i>${cm}</i>` : ''}</span>`
    );
  }
  const topPct = Math.max(2, Math.min(40, (topM / heightCm) * 100));
  const bottomPct = Math.max(2, Math.min(40, (bottomM / heightCm) * 100));
  vRulerEl.innerHTML = `
    <div class="wvr-margin-shade is-top" style="height:${topPct.toFixed(2)}%;" title="Margin Atas: ${topM} cm"></div>
    <div class="wvr-margin-shade is-bottom" style="height:${bottomPct.toFixed(2)}%;" title="Margin Bawah: ${bottomM} cm"></div>
    ${ticks.join('')}
    <button type="button" class="wvr-marker is-top" data-vruler-handle="top-margin" style="top:${topPct.toFixed(2)}%;" title="Geser Margin Atas (${topM.toFixed(1)} cm)">▶</button>
    <button type="button" class="wvr-marker is-bottom" data-vruler-handle="bottom-margin" style="bottom:${bottomPct.toFixed(2)}%;" title="Geser Margin Bawah (${bottomM.toFixed(1)} cm)">▶</button>
  `;

  if (typeof onChangeVerticalMargins !== 'function') return;

  const hostPaperArea =
    guideHostEl ||
    vRulerEl.closest('.ws-center-scroll, .smart-canvas-shell, .word-workspace-main')?.querySelector('.ws-paper-zoom-box, .smart-pages-stack, .word-desk') ||
    null;

  const ensureVGuide = (pctFromTop, labelText) => {
    if (!hostPaperArea) return;
    if (getComputedStyle(hostPaperArea).position === 'static') {
      hostPaperArea.style.position = 'relative';
    }
    let guide = hostPaperArea.querySelector('.wvr-drag-guide-line');
    if (!guide) {
      guide = document.createElement('div');
      guide.className = 'wvr-drag-guide-line';
      hostPaperArea.appendChild(guide);
    }
    guide.style.top = `${pctFromTop.toFixed(2)}%`;
    guide.innerHTML = `<span class="wvr-drag-guide-pill">${labelText}</span>`;
  };

  const clearVGuide = () => {
    hostPaperArea?.querySelectorAll('.wvr-drag-guide-line').forEach(el => el.remove());
  };

  const attachVDrag = (handleEl, kind) => {
    if (!handleEl) return;
    handleEl.addEventListener('mousedown', (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      const rulerRect = vRulerEl.getBoundingClientRect();
      if (rulerRect.height <= 30) return;
      const shadeTopEl = vRulerEl.querySelector('.wvr-margin-shade.is-top');
      const shadeBottomEl = vRulerEl.querySelector('.wvr-margin-shade.is-bottom');
      let committedTop = topM;
      let committedBottom = bottomM;
      let moved = false;

      handleEl.classList.add('is-dragging');

      const onMove = (mEv) => {
        moved = true;
        const relY = Math.max(0, Math.min(rulerRect.height, mEv.clientY - rulerRect.top));
        const rawCm = (relY / rulerRect.height) * heightCm;
        const snappedCm = Math.round(rawCm * 10) / 10;

        if (kind === 'top-margin') {
          const maxTop = Math.max(1, Number((heightCm - committedBottom - 6).toFixed(1)));
          committedTop = Math.max(0.5, Math.min(Math.min(6.0, maxTop), snappedCm));
          const pct = (committedTop / heightCm) * 100;
          handleEl.style.top = `${pct.toFixed(2)}%`;
          if (shadeTopEl) shadeTopEl.style.height = `${pct.toFixed(2)}%`;
          ensureVGuide(pct, `Margin Atas: ${committedTop.toFixed(1)} cm`);
        } else {
          const fromBottomCm = Math.round((heightCm - rawCm) * 10) / 10;
          const maxBottom = Math.max(1, Number((heightCm - committedTop - 6).toFixed(1)));
          committedBottom = Math.max(0.5, Math.min(Math.min(6.0, maxBottom), fromBottomCm));
          const pctBottom = (committedBottom / heightCm) * 100;
          handleEl.style.bottom = `${pctBottom.toFixed(2)}%`;
          if (shadeBottomEl) shadeBottomEl.style.height = `${pctBottom.toFixed(2)}%`;
          ensureVGuide(100 - pctBottom, `Margin Bawah: ${committedBottom.toFixed(1)} cm`);
        }
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        handleEl.classList.remove('is-dragging');
        clearVGuide();
        if (!moved) return;
        topM = committedTop;
        bottomM = committedBottom;
        onChangeVerticalMargins({ top: committedTop, bottom: committedBottom });
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });
  };

  attachVDrag(vRulerEl.querySelector('[data-vruler-handle="top-margin"]'), 'top-margin');
  attachVDrag(vRulerEl.querySelector('[data-vruler-handle="bottom-margin"]'), 'bottom-margin');
}

/**
 * Mengekstrak daftar heading / struktur dokumen dari DOM kanvas
 */
export function extractDocumentOutline(rootEl, { pageSelector = '.smart-editable-page' } = {}) {
  if (!rootEl) return [];
  const items = [];
  const pages = [...rootEl.querySelectorAll(pageSelector)];
  const targets = pages.length > 0 ? pages : [rootEl];

  targets.forEach((pageEl, pageIdx) => {
    const nodes = pageEl.querySelectorAll('h1, h2, h3, h4, .font-title, p, div');
    nodes.forEach((node) => {
      if (node.closest('table') || node.closest('.no-print')) return;
      const tag = node.tagName.toLowerCase();
      const rawText = (node.innerText || node.textContent || '').replace(/\s+/g, ' ').trim();
      if (!rawText || rawText.length < 3 || rawText.length > 140) return;

      let level = 0;
      if (tag === 'h1' || node.classList.contains('font-title')) level = 1;
      else if (tag === 'h2') level = 2;
      else if (tag === 'h3' || tag === 'h4') level = 3;
      else if (tag === 'p' || tag === 'div') {
        const directBold = node.querySelector('strong, b');
        const isAllCapsHeading = rawText.length <= 70 && rawText === rawText.toUpperCase() && /[A-Z]{4,}/.test(rawText);
        const isNumberedSection = /^([IVX]+\.|[A-Z]\.|BAB\s|LAMPIRAN\s|SURAT\s)/i.test(rawText) && rawText.length <= 85;
        if (isAllCapsHeading && (directBold || node.style?.textAlign === 'center')) {
          level = 1;
        } else if (isNumberedSection && (directBold || isAllCapsHeading)) {
          level = 2;
        }
      }

      if (level > 0) {
        if (items.some(it => it.el === node || (it.pageIdx === pageIdx && it.text === rawText))) return;
        items.push({
          id: `outline-${pageIdx}-${items.length}`,
          level,
          text: rawText,
          pageIdx,
          el: node
        });
      }
    });
  });

  return items.slice(0, 60);
}

/**
 * Memasang Contextual Floating Selection Toolbar saat pengguna menyeleksi teks di editor
 */
let activeFloatingToolbarCleanup = null;

export function attachFloatingSelectionToolbar({
  scopeEl,
  onCommand = null,
  onAskAiSelection = null
}) {
  if (!scopeEl) return () => {};
  if (typeof activeFloatingToolbarCleanup === 'function') {
    try { activeFloatingToolbarCleanup(); } catch {}
    activeFloatingToolbarCleanup = null;
  }

  let bar = document.getElementById('ws-floating-selection-toolbar');
  if (!bar) {
    bar = document.createElement('div');
    bar.id = 'ws-floating-selection-toolbar';
    bar.className = 'ws-float-sel-bar hidden no-print';
    bar.setAttribute('role', 'toolbar');
    bar.setAttribute('aria-label', 'Pemformatan teks terpilih');
    bar.innerHTML = `
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="bold" title="Tebal (Ctrl+B)" aria-label="Tebal"><strong>B</strong></button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="italic" title="Miring (Ctrl+I)" aria-label="Miring"><em>I</em></button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="underline" title="Garis Bawah (Ctrl+U)" aria-label="Garis Bawah"><u>U</u></button>
      <span class="ws-fsb-sep"></span>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="justifyLeft" title="Rata Kiri" aria-label="Rata Kiri">${uiIcon('alignLeft', 14)}</button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="justifyCenter" title="Rata Tengah" aria-label="Rata Tengah">${uiIcon('alignCenter', 14)}</button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="justifyFull" title="Rata Kiri-Kanan" aria-label="Rata Kiri-Kanan">${uiIcon('alignJustify', 14)}</button>
      <span class="ws-fsb-sep"></span>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="hiliteColor" data-fsb-val="#fef08a" title="Sorot Kuning" aria-label="Sorot Kuning"><span class="ws-fsb-hl">ab</span></button>
      <button type="button" class="ws-fsb-btn" data-fsb-cmd="removeFormat" title="Bersihkan Format" aria-label="Bersihkan Format">${uiIcon('eraser', 14)}</button>
      <span class="ws-fsb-sep"></span>
      <button type="button" class="ws-fsb-ai-btn" data-fsb-ai="1" title="Edit teks terpilih menggunakan AI Copilot" aria-label="Edit dengan AI">
        ${uiIcon('sparkle', 13)} <span>AI Edit</span>
      </button>
    `;
    document.body.appendChild(bar);
  }

  let savedText = '';
  let hideTimer = null;

  const hideBar = () => {
    bar.classList.add('hidden');
  };

  const positionBar = () => {
    if (!scopeEl.isConnected) {
      hideBar();
      return;
    }
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || sel.rangeCount === 0) {
      hideBar();
      return;
    }
    const selectedText = sel.toString().trim();
    if (!selectedText || selectedText.length < 1) {
      hideBar();
      return;
    }
    const anchorEl = sel.anchorNode?.nodeType === 1 ? sel.anchorNode : sel.anchorNode?.parentElement;
    if (!anchorEl || !scopeEl.contains(anchorEl) || !anchorEl.closest('[contenteditable="true"]')) {
      hideBar();
      return;
    }
    savedText = selectedText;
    const range = sel.getRangeAt(0);
    const rect = range.getBoundingClientRect();
    if (!rect || (rect.width === 0 && rect.height === 0)) {
      hideBar();
      return;
    }

    // Tandai tombol aktif
    bar.querySelectorAll('[data-fsb-cmd]').forEach((b) => {
      const cmd = b.dataset.fsbCmd;
      let active = false;
      try { active = Boolean(document.queryCommandState(cmd)); } catch {}
      b.classList.toggle('is-active', active);
    });

    bar.classList.remove('hidden');
    const barRect = bar.getBoundingClientRect();
    const top = Math.max(8, rect.top - barRect.height - 10);
    const left = Math.max(10, Math.min(window.innerWidth - barRect.width - 10, rect.left + (rect.width / 2) - (barRect.width / 2)));
    bar.style.top = `${Math.round(top)}px`;
    bar.style.left = `${Math.round(left)}px`;
  };

  const onMouseDownBar = (e) => {
    e.preventDefault();
  };

  const onClickBar = (e) => {
    const cmdBtn = e.target.closest('[data-fsb-cmd]');
    if (cmdBtn) {
      const cmd = cmdBtn.dataset.fsbCmd;
      const val = cmdBtn.dataset.fsbVal || null;
      if (typeof onCommand === 'function') onCommand(cmd, val);
      else document.execCommand(cmd, false, val);
      setTimeout(positionBar, 20);
      return;
    }
    const aiBtn = e.target.closest('[data-fsb-ai]');
    if (aiBtn) {
      hideBar();
      if (typeof onAskAiSelection === 'function') {
        onAskAiSelection(savedText);
      }
    }
  };

  const onSelectionCheck = () => {
    if (hideTimer) clearTimeout(hideTimer);
    hideTimer = setTimeout(positionBar, 40);
  };

  const onKeyDown = (e) => {
    if (e.key === 'Escape') hideBar();
  };

  bar.addEventListener('mousedown', onMouseDownBar);
  bar.addEventListener('click', onClickBar);
  document.addEventListener('selectionchange', onSelectionCheck);
  scopeEl.addEventListener('mouseup', onSelectionCheck);
  document.addEventListener('keydown', onKeyDown);

  const cleanup = () => {
    bar.removeEventListener('mousedown', onMouseDownBar);
    bar.removeEventListener('click', onClickBar);
    document.removeEventListener('selectionchange', onSelectionCheck);
    scopeEl.removeEventListener('mouseup', onSelectionCheck);
    document.removeEventListener('keydown', onKeyDown);
    hideBar();
    if (activeFloatingToolbarCleanup === cleanup) {
      activeFloatingToolbarCleanup = null;
    }
  };
  activeFloatingToolbarCleanup = cleanup;
  return cleanup;
}

/**
 * Memberitahu Application Header mengenai judul dokumen aktif & status autosave
 */
export function dispatchHeaderDocMeta({
  title = '',
  saveStatus = 'Tersimpan otomatis',
  saveState = 'saved', // 'saved' | 'saving' | 'unsaved' | 'offline'
  editorKind = 'smart-canvas'
} = {}) {
  if (typeof window === 'undefined') return;
  window.dispatchEvent(new CustomEvent('docbuilder:header-doc-sync', {
    detail: { title, saveStatus, saveState, editorKind }
  }));
}

/**
 * Portal + Fixed-Position Ribbon Popover Manager
 * Mengatasi clipping dari overflow-x: auto pada .ws-ribbon-body dan z-index stacking context
 * sehingga menu Margin, Inden/Spasi Paragraf, maupun menu sisip selalu tampil di depan kanvas.
 */
let activeFixedPopoverState = null;

function positionFixedRibbonPopover(anchorBtn, menuEl, options = {}) {
  if (!anchorBtn || !menuEl || !anchorBtn.isConnected || !menuEl.isConnected) return;
  const gap = Number(options.gap ?? 6);
  const pad = Number(options.viewportPadding ?? 10);
  const anchorRect = anchorBtn.getBoundingClientRect();
  const vw = window.innerWidth || document.documentElement.clientWidth || 1280;
  const vh = window.innerHeight || document.documentElement.clientHeight || 720;

  menuEl.style.position = 'fixed';
  menuEl.style.zIndex = '9600';
  menuEl.style.right = 'auto';
  menuEl.style.bottom = 'auto';
  menuEl.style.maxWidth = `${Math.max(220, vw - pad * 2)}px`;
  menuEl.style.maxHeight = `${Math.max(180, vh - pad * 2)}px`;

  // Ukur dimensi alami popover setelah terlihat
  const menuRect = menuEl.getBoundingClientRect();
  const menuW = menuRect.width || 260;
  const menuH = menuRect.height || 240;

  let left = options.align === 'right'
    ? (anchorRect.right - menuW)
    : anchorRect.left;
  left = Math.max(pad, Math.min(vw - menuW - pad, left));

  const spaceBelow = vh - anchorRect.bottom - gap - pad;
  const spaceAbove = anchorRect.top - gap - pad;
  let top = anchorRect.bottom + gap;
  let maxH = Math.max(160, spaceBelow);

  if (spaceBelow < menuH && spaceAbove > spaceBelow) {
    top = Math.max(pad, anchorRect.top - Math.min(menuH, spaceAbove) - gap);
    maxH = Math.max(160, spaceAbove);
  }

  menuEl.style.left = `${Math.round(left)}px`;
  menuEl.style.top = `${Math.round(top)}px`;
  menuEl.style.maxHeight = `${Math.round(maxH)}px`;
}

export function closeFixedRibbonPopover(menuEl = null) {
  const st = activeFixedPopoverState;
  if (!st) return;
  if (menuEl && st.menuEl !== menuEl) {
    menuEl.classList.add('hidden');
    menuEl.classList.remove('ws-fixed-popover');
    return;
  }

  activeFixedPopoverState = null;
  document.removeEventListener('click', st.onDocClick, true);
  document.removeEventListener('keydown', st.onKeyDown, true);
  window.removeEventListener('resize', st.onViewportChange);
  window.removeEventListener('scroll', st.onViewportChange, true);

  st.menuEl.classList.add('hidden');
  st.menuEl.classList.remove('ws-fixed-popover');
  st.menuEl.style.position = '';
  st.menuEl.style.top = '';
  st.menuEl.style.left = '';
  st.menuEl.style.right = '';
  st.menuEl.style.bottom = '';
  st.menuEl.style.zIndex = '';
  st.menuEl.style.maxWidth = '';
  st.menuEl.style.maxHeight = '';

  if (st.anchorBtn?.isConnected) {
    st.anchorBtn.setAttribute('aria-expanded', 'false');
    st.anchorBtn.classList.remove('is-popover-open');
  }

  // Kembalikan ke induk asli bila induk masih terpasang di DOM; jika tidak, hapus agar tidak yatim
  if (st.origParent && st.origParent.isConnected) {
    if (st.origNextSibling && st.origNextSibling.parentNode === st.origParent) {
      st.origParent.insertBefore(st.menuEl, st.origNextSibling);
    } else {
      st.origParent.appendChild(st.menuEl);
    }
  } else if (st.menuEl.parentNode === document.body) {
    st.menuEl.remove();
  }
}

export function closeAllFixedRibbonPopovers() {
  closeFixedRibbonPopover();
}

export function toggleFixedRibbonPopover(anchorBtn, menuEl, options = {}) {
  if (!anchorBtn || !menuEl) return false;
  const alreadyOpen = Boolean(
    activeFixedPopoverState &&
    activeFixedPopoverState.menuEl === menuEl &&
    !menuEl.classList.contains('hidden')
  );
  closeFixedRibbonPopover();
  if (alreadyOpen) return false;

  const origParent = menuEl.parentNode;
  const origNextSibling = menuEl.nextSibling;

  if (typeof document !== 'undefined' && document.body && menuEl.parentNode !== document.body) {
    document.body.appendChild(menuEl);
  }

  menuEl.classList.add('ws-fixed-popover');
  menuEl.classList.remove('hidden');
  anchorBtn.setAttribute('aria-expanded', 'true');
  anchorBtn.classList.add('is-popover-open');

  positionFixedRibbonPopover(anchorBtn, menuEl, options);

  const onDocClick = (e) => {
    if (!anchorBtn.isConnected) {
      closeFixedRibbonPopover(menuEl);
      return;
    }
    if (menuEl.contains(e.target) || anchorBtn.contains(e.target)) return;
    closeFixedRibbonPopover(menuEl);
  };

  const onKeyDown = (e) => {
    if (e.key === 'Escape') {
      closeFixedRibbonPopover(menuEl);
      try { anchorBtn.focus(); } catch {}
    }
  };

  const onViewportChange = (e) => {
    if (!anchorBtn.isConnected) {
      closeFixedRibbonPopover(menuEl);
      return;
    }
    if (e?.type === 'scroll' && e.target && menuEl.contains(e.target)) {
      return;
    }
    positionFixedRibbonPopover(anchorBtn, menuEl, options);
  };

  activeFixedPopoverState = {
    anchorBtn,
    menuEl,
    origParent,
    origNextSibling,
    onDocClick,
    onKeyDown,
    onViewportChange
  };

  setTimeout(() => {
    if (activeFixedPopoverState?.menuEl === menuEl) {
      document.addEventListener('click', onDocClick, true);
      document.addEventListener('keydown', onKeyDown, true);
      window.addEventListener('resize', onViewportChange);
      window.addEventListener('scroll', onViewportChange, true);
    }
  }, 0);

  return true;
}

/**
 * Toggle layar penuh browser dengan aman
 */
export async function toggleAppFullscreen() {
  try {
    if (!document.fullscreenElement) {
      await document.documentElement.requestFullscreen();
      return true;
    } else {
      await document.exitFullscreen();
      return false;
    }
  } catch {
    return Boolean(document.fullscreenElement);
  }
}

export function clearCanvasSnapGuides(hostEl) {
  if (!hostEl) return;
  hostEl.querySelectorAll(':scope > .canvas-snap-guide-v, :scope > .canvas-snap-guide-h').forEach(el => el.remove());
}

/**
 * Mengumpulkan titik magnet (garis bantu vertikal & horizontal) di dalam halaman kanvas:
 * - Tengah horizontal halaman
 * - Rata kiri / tengah blok Tanda Tangan ("Kepala Sekolah", nama penandatangan)
 * - Titik tengah ruang TTD (antara baris jabatan dan nama penandatangan)
 */
export function collectSheetSnapTargets(sheetEl, containerRect) {
  const xTargets = [];
  const yTargets = [];
  if (!containerRect || containerRect.width <= 10 || containerRect.height <= 10) {
    return { xTargets, yTargets };
  }

  xTargets.push({
    px: containerRect.left + containerRect.width / 2,
    pct: 50,
    align: 'center',
    label: 'Tengah Halaman'
  });

  if (!sheetEl) return { xTargets, yTargets };

  const sigTables = [...sheetEl.querySelectorAll('table[data-smart-role="signature"], table.smart-sig-table, .signature-block, .sheet-signature-wrapper .sig-box')];
  sigTables.forEach((sigRoot) => {
    const cells = sigRoot.matches('table')
      ? [...sigRoot.querySelectorAll('td, th')]
      : [sigRoot];
    cells.forEach((cell) => {
      const text = (cell.textContent || '').trim();
      if (!text) return;
      const cellRect = cell.getBoundingClientRect();
      if (cellRect.width < 20 || cellRect.height < 12) return;

      const centerXPct = ((cellRect.left + cellRect.width / 2 - containerRect.left) / containerRect.width) * 100;
      xTargets.push({
        px: cellRect.left + cellRect.width / 2,
        pct: centerXPct,
        align: 'center',
        label: 'Tengah Kolom TTD'
      });

      const leftPct = ((cellRect.left - containerRect.left) / containerRect.width) * 100;
      xTargets.push({
        px: cellRect.left,
        pct: leftPct,
        align: 'left',
        label: 'Rata Kiri TTD'
      });

      const blocks = [...cell.querySelectorAll('p, div, span, strong, #editable-sig-title, #editable-sig-name')];
      let roleLineRect = null;
      let nameLineRect = null;
      for (const el of blocks) {
        const t = (el.textContent || '').replace(/\s+/g, ' ').trim();
        if (!t) continue;
        if (!roleLineRect && (el.id === 'editable-sig-title' || (/kepala|ketua|mengetahui|tata usaha|panitia/i.test(t) && t.length < 70))) {
          roleLineRect = el.getBoundingClientRect();
        }
        if (el.id === 'editable-sig-name' || el.classList?.contains('font-bold-underline') || /<u>/i.test(el.innerHTML) || (el.tagName === 'STRONG' && !/mengetahui|kepala/i.test(t))) {
          nameLineRect = el.getBoundingClientRect();
        }
      }
      if (roleLineRect && roleLineRect.width > 12) {
        xTargets.push({
          px: roleLineRect.left,
          pct: ((roleLineRect.left - containerRect.left) / containerRect.width) * 100,
          align: 'left',
          label: 'Rata Kiri Jabatan TTD'
        });
        xTargets.push({
          px: roleLineRect.left + roleLineRect.width / 2,
          pct: ((roleLineRect.left + roleLineRect.width / 2 - containerRect.left) / containerRect.width) * 100,
          align: 'center',
          label: 'Tengah Jabatan TTD'
        });
      }
      if (roleLineRect && nameLineRect && nameLineRect.top > roleLineRect.bottom + 8) {
        const midY = (roleLineRect.bottom + nameLineRect.top) / 2;
        yTargets.push({
          px: midY,
          pct: ((midY - containerRect.top) / containerRect.height) * 100,
          align: 'center',
          label: 'Tengah Ruang TTD'
        });
      }
    });
  });

  return { xTargets, yTargets };
}

/**
 * Menghitung koreksi snap (dalam screen px) terhadap candidate box rect, lalu merender garis bantu visual.
 */
export function computeCanvasSnapAdjustment(hostEl, containerRect, candidateRect, targets, thresholdPx = 7) {
  let snapDx = 0;
  let snapDy = 0;
  let matchedX = null;
  let matchedY = null;

  const candCenterX = candidateRect.left + candidateRect.width / 2;
  const candCenterY = candidateRect.top + candidateRect.height / 2;

  let bestDistX = thresholdPx + 1;
  for (const t of targets?.xTargets || []) {
    const compareX = t.align === 'left' ? candidateRect.left : candCenterX;
    const diff = t.px - compareX;
    if (Math.abs(diff) < bestDistX) {
      bestDistX = Math.abs(diff);
      snapDx = diff;
      matchedX = t;
    }
  }

  let bestDistY = thresholdPx + 1;
  for (const t of targets?.yTargets || []) {
    const compareY = t.align === 'top' ? candidateRect.top : candCenterY;
    const diff = t.px - compareY;
    if (Math.abs(diff) < bestDistY) {
      bestDistY = Math.abs(diff);
      snapDy = diff;
      matchedY = t;
    }
  }

  clearCanvasSnapGuides(hostEl);
  if (hostEl && (matchedX || matchedY)) {
    if (matchedX) {
      const lineV = document.createElement('div');
      lineV.className = 'canvas-snap-guide-v';
      lineV.style.left = `${matchedX.pct.toFixed(2)}%`;
      lineV.innerHTML = `<span class="canvas-snap-label">${matchedX.label}</span>`;
      hostEl.appendChild(lineV);
    }
    if (matchedY) {
      const lineH = document.createElement('div');
      lineH.className = 'canvas-snap-guide-h';
      lineH.style.top = `${matchedY.pct.toFixed(2)}%`;
      lineH.innerHTML = `<span class="canvas-snap-label">${matchedY.label}</span>`;
      hostEl.appendChild(lineH);
    }
  }

  return { snapDx, snapDy, matchedX, matchedY };
}

/**
 * Gesture Cubit 2 Jari (Touch Pinch) + Trackpad Pinch / Ctrl+Scroll Wheel Zoom ala Microsoft Word.
 * Menjaga titik fokus di jari/kursor dan mencegah browser men-zoom seluruh UI aplikasi.
 */
export function attachCanvasPinchAndWheelZoom({
  deskEl,
  hudEl = null,
  minZoom = 0.3,
  maxZoom = 2.0,
  getZoom = () => 1,
  onZoomChange = null,
  onZoomCommit = null
} = {}) {
  if (!deskEl) return () => {};

  let pinchActive = false;
  let pinchStartDist = 0;
  let pinchStartZoom = 1;
  let pinchAnchorDocX = 0;
  let pinchAnchorDocY = 0;
  let pinchRafId = null;
  let hudHideTimer = null;
  let wheelCommitTimer = null;
  let pendingPinchZoom = 1;
  let pendingMidClientX = 0;
  let pendingMidClientY = 0;

  const clampZoom = (val) => Math.max(minZoom, Math.min(maxZoom, Number(Number(val).toFixed(2))));

  const showHud = (zoomVal) => {
    if (!hudEl) return;
    if (hudHideTimer) clearTimeout(hudHideTimer);
    hudEl.textContent = `${Math.round(zoomVal * 100)}%`;
    hudEl.classList.remove('hidden');
  };

  const scheduleHideHud = () => {
    if (!hudEl) return;
    if (hudHideTimer) clearTimeout(hudHideTimer);
    hudHideTimer = setTimeout(() => hudEl.classList.add('hidden'), 750);
  };

  const applyAnchoredZoom = (nextZoom, clientX, clientY, anchorX, anchorY) => {
    if (typeof onZoomChange === 'function') onZoomChange(nextZoom);
    const rect = deskEl.getBoundingClientRect();
    const localX = clientX - rect.left;
    const localY = clientY - rect.top;
    deskEl.scrollLeft = Math.max(0, Math.round(anchorX * nextZoom - localX));
    deskEl.scrollTop = Math.max(0, Math.round(anchorY * nextZoom - localY));
    showHud(nextZoom);
  };

  const getTouchDist = (t1, t2) => Math.hypot((t2.clientX || 0) - (t1.clientX || 0), (t2.clientY || 0) - (t1.clientY || 0));

  const onTouchStart = (e) => {
    if (e.touches.length === 2) {
      const t1 = e.touches[0];
      const t2 = e.touches[1];
      const dist = getTouchDist(t1, t2);
      if (dist < 10) return;
      const rect = deskEl.getBoundingClientRect();
      const midX = ((t1.clientX + t2.clientX) / 2) - rect.left;
      const midY = ((t1.clientY + t2.clientY) / 2) - rect.top;
      pinchActive = true;
      pinchStartDist = dist;
      pinchStartZoom = Math.max(minZoom, Number(getZoom()) || 1);
      pinchAnchorDocX = (deskEl.scrollLeft + midX) / pinchStartZoom;
      pinchAnchorDocY = (deskEl.scrollTop + midY) / pinchStartZoom;
      pendingPinchZoom = pinchStartZoom;
      showHud(pinchStartZoom);
    } else {
      pinchActive = false;
    }
  };

  const onTouchMove = (e) => {
    if (!pinchActive || e.touches.length !== 2 || pinchStartDist < 10) return;
    e.preventDefault();
    const t1 = e.touches[0];
    const t2 = e.touches[1];
    const dist = getTouchDist(t1, t2);
    const scaleFactor = dist / pinchStartDist;
    pendingPinchZoom = clampZoom(pinchStartZoom * scaleFactor);
    pendingMidClientX = (t1.clientX + t2.clientX) / 2;
    pendingMidClientY = (t1.clientY + t2.clientY) / 2;

    if (pinchRafId) return;
    pinchRafId = requestAnimationFrame(() => {
      pinchRafId = null;
      if (!deskEl.isConnected) return;
      applyAnchoredZoom(pendingPinchZoom, pendingMidClientX, pendingMidClientY, pinchAnchorDocX, pinchAnchorDocY);
    });
  };

  const finishPinch = (e) => {
    if (!pinchActive) return;
    if (!e.touches || e.touches.length < 2) {
      pinchActive = false;
      const finalZoom = clampZoom(pendingPinchZoom);
      if (typeof onZoomCommit === 'function') onZoomCommit(finalZoom);
      scheduleHideHud();
    }
  };

  const onWheel = (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    e.preventDefault();
    e.stopPropagation();
    const prevZoom = Math.max(minZoom, Number(getZoom()) || 1);
    const rect = deskEl.getBoundingClientRect();
    const localX = (e.clientX || rect.left + rect.width / 2) - rect.left;
    const localY = (e.clientY || rect.top + rect.height / 2) - rect.top;
    const anchorX = (deskEl.scrollLeft + localX) / prevZoom;
    const anchorY = (deskEl.scrollTop + localY) / prevZoom;

    const rawDelta = e.deltaY || 0;
    if (!rawDelta) return;
    const deltaStep = e.deltaMode === 1
      ? 0.08 * Math.sign(rawDelta)
      : Math.max(-0.14, Math.min(0.14, rawDelta * 0.0025));
    const nextZoom = clampZoom(prevZoom - deltaStep);
    if (nextZoom === prevZoom) {
      showHud(nextZoom);
      scheduleHideHud();
      return;
    }

    applyAnchoredZoom(nextZoom, e.clientX || rect.left, e.clientY || rect.top, anchorX, anchorY);
    if (wheelCommitTimer) clearTimeout(wheelCommitTimer);
    wheelCommitTimer = setTimeout(() => {
      if (typeof onZoomCommit === 'function') onZoomCommit(nextZoom);
      scheduleHideHud();
    }, 180);
  };

  deskEl.addEventListener('touchstart', onTouchStart, { passive: true });
  deskEl.addEventListener('touchmove', onTouchMove, { passive: false });
  deskEl.addEventListener('touchend', finishPinch, { passive: true });
  deskEl.addEventListener('touchcancel', finishPinch, { passive: true });
  deskEl.addEventListener('wheel', onWheel, { passive: false });

  return () => {
    deskEl.removeEventListener('touchstart', onTouchStart);
    deskEl.removeEventListener('touchmove', onTouchMove);
    deskEl.removeEventListener('touchend', finishPinch);
    deskEl.removeEventListener('touchcancel', finishPinch);
    deskEl.removeEventListener('wheel', onWheel);
  };
}

export { STORAGE_KEYS };
