/**
 * documentThumbnailHelper.js
 * Helper untuk merender pratinjau mini (thumbnail 1:1 berskala) dokumen Word/Surat
 * pada mode tampilan Kartu (Card) di Surat Keluar dan Gudang Surat.
 */

const VIEW_MODE_CACHE = new Map();

/**
 * Muat mode tampilan tersimpan ('list' | 'card') dari localStorage dengan aman.
 */
export function loadPersistedViewMode(storageKey, defaultMode = 'card') {
  const normalizedDefault = defaultMode === 'list' ? 'list' : 'card';
  if (VIEW_MODE_CACHE.has(storageKey)) {
    return VIEW_MODE_CACHE.get(storageKey);
  }
  try {
    if (typeof localStorage !== 'undefined') {
      const raw = String(localStorage.getItem(storageKey) || '').trim().toLowerCase();
      if (raw === 'list') {
        VIEW_MODE_CACHE.set(storageKey, 'list');
        return 'list';
      }
      if (raw === 'card' || raw === 'grid') {
        VIEW_MODE_CACHE.set(storageKey, 'card');
        return 'card';
      }
    }
  } catch {
    // Abaikan error storage pada mode private/test
  }
  VIEW_MODE_CACHE.set(storageKey, normalizedDefault);
  return normalizedDefault;
}

/**
 * Simpan mode tampilan ('list' | 'card') ke localStorage.
 */
export function persistViewMode(storageKey, mode) {
  const normalized = mode === 'list' ? 'list' : 'card';
  VIEW_MODE_CACHE.set(storageKey, normalized);
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(storageKey, normalized);
    }
  } catch {
    // Abaikan error storage
  }
  return normalized;
}

/**
 * Kembalikan HTML segmented toggle switch (List | Card) yang konsisten dengan sistem.
 */
export function buildViewModeToggleHtml({ activeMode = 'card', attrName = 'data-view-mode', extraClass = '' } = {}) {
  const mode = activeMode === 'list' ? 'list' : 'card';
  const cls = ['doc-vault-view-switch', extraClass].filter(Boolean).join(' ');
  const listIcon = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/></svg>';
  const cardIcon = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/></svg>';
  return `
    <div class="${cls}" role="group" aria-label="Mode tampilan data">
      <button type="button" class="doc-vault-view-btn ${mode === 'list' ? 'is-active' : ''}" ${attrName}="list" title="Tampilan Daftar Tabel (List)">
        ${listIcon}<span>List</span>
      </button>
      <button type="button" class="doc-vault-view-btn ${mode === 'card' ? 'is-active' : ''}" ${attrName}="card" title="Tampilan Kartu Pratinjau Dokumen (Card)">
        ${cardIcon}<span>Card</span>
      </button>
    </div>
  `;
}

/**
 * Hitung estimasi dimensi halaman dan skala CSS agar tidak ada lonjakan layout sebelum ResizeObserver jalan.
 */
export function computeMiniPaperMetrics(paperSize = 'a4', orientation = 'portrait') {
  const size = String(paperSize || 'a4').toLowerCase();
  const isLandscape = String(orientation || 'portrait').toLowerCase() === 'landscape';
  let wMm = 210;
  let hMm = 297;
  if (size === 'f4') {
    wMm = 215;
    hMm = 330;
  } else if (size === 'letter') {
    wMm = 215.9;
    hMm = 279.4;
  } else if (size === 'legal') {
    wMm = 215.9;
    hMm = 355.6;
  }
  const sheetW = isLandscape ? hMm : wMm;
  const sheetH = isLandscape ? wMm : hMm;
  return { sheetW, sheetH, isLandscape };
}

/**
 * Bungkus hasil renderReadOnlyDocumentHtml(..., { firstPageOnly: true }) ke bingkai thumbnail berskala.
 */
export function buildMiniatureDocumentThumbHtml({
  renderedHtml = '',
  paperSize = 'a4',
  orientation = 'portrait',
  totalPages = 1,
  docId = '',
  needsHydrate = false,
  badgeText = '',
  titleAttr = 'Klik untuk melihat pratinjau penuh 1:1'
} = {}) {
  const { sheetW, sheetH } = computeMiniPaperMetrics(paperSize, orientation);
  const pageBadge = totalPages > 1 ? `1 / ${totalPages} Hal` : (badgeText || '');
  const escapedId = String(docId || '').replace(/"/g, '&quot;');
  const escapedTitle = String(titleAttr || '').replace(/"/g, '&quot;');
  const escapedBadge = String(pageBadge || '').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  return `
    <div class="doc-mini-thumb-stage" data-mini-doc-id="${escapedId}" data-needs-hydrate="${needsHydrate ? '1' : '0'}" title="${escapedTitle}" style="--sheet-w-mm:${sheetW};--sheet-h-mm:${sheetH};">
      <div class="doc-mini-paper-slot" data-mini-slot="${escapedId}">
        <div class="doc-mini-paper-scale">
          ${renderedHtml}
        </div>
      </div>
      ${escapedBadge ? `<span class="doc-mini-page-badge">${escapedBadge}</span>` : ''}
      <span class="doc-mini-hover-hint">Pratinjau 1:1</span>
    </div>
  `;
}

/**
 * Sesuaikan skala dan ukuran `.doc-mini-paper-slot` agar kertas tepat muat rapi di dalam `.doc-mini-thumb-stage`.
 */
export function resizeMiniThumbSlot(stageEl) {
  if (!stageEl) return;
  const slot = stageEl.querySelector('.doc-mini-paper-slot');
  if (!slot) return;

  const style = typeof getComputedStyle === 'function' ? getComputedStyle(stageEl) : null;
  const padX = style ? (parseFloat(style.paddingLeft) || 0) + (parseFloat(style.paddingRight) || 0) : 24;
  const padY = style ? (parseFloat(style.paddingTop) || 0) + (parseFloat(style.paddingBottom) || 0) : 24;
  const rect = typeof stageEl.getBoundingClientRect === 'function' ? stageEl.getBoundingClientRect() : null;
  const availW = Math.max(120, (stageEl.clientWidth || rect?.width || 240) - padX);
  const availH = Math.max(140, (stageEl.clientHeight || rect?.height || 295) - padY);

  const pdfImg = slot.querySelector('.doc-mini-pdf-img');
  if (pdfImg) {
    slot.style.width = `${Math.round(availW)}px`;
    slot.style.height = 'auto';
    slot.style.maxHeight = `${Math.round(availH)}px`;
    return;
  }

  const paper = slot.querySelector('.smart-paper-sheet');
  const sheetWmm = parseFloat(stageEl.style.getPropertyValue('--sheet-w-mm')) || 210;
  const sheetHmm = parseFloat(stageEl.style.getPropertyValue('--sheet-h-mm')) || 297;
  const fallbackPw = Math.round(sheetWmm * (96 / 25.4));
  const fallbackPh = Math.round(sheetHmm * (96 / 25.4));

  const pw = paper?.offsetWidth && paper.offsetWidth > 100 && paper.offsetWidth < 3000 ? paper.offsetWidth : fallbackPw;
  const ph = paper?.offsetHeight && paper.offsetHeight > 100 && paper.offsetHeight < 3000 ? paper.offsetHeight : fallbackPh;

  const scale = Math.max(0.14, Math.min(0.48, availW / pw, availH / ph));
  const scaledW = Math.max(80, Math.round(pw * scale));
  const scaledH = Math.max(100, Math.round(ph * scale));

  slot.style.setProperty('--mini-scale', scale.toFixed(4));
  slot.style.width = `${scaledW}px`;
  slot.style.height = `${scaledH}px`;

  if (paper) {
    paper.style.transform = `scale(${scale.toFixed(4)})`;
    paper.style.transformOrigin = 'top left';
    paper.style.margin = '0';
  }
}

/**
 * Render halaman ke-1 dari PDF base64 ke DataURL JPEG ringan untuk thumbnail arsip PDF 1:1.
 */
async function renderFirstPdfPageToImageUrl(pdfBase64, maxWidthPx = 420) {
  if (!pdfBase64) return '';
  try {
    const cleanB64 = String(pdfBase64).replace(/^data:application\/pdf;base64,/i, '').replace(/\s+/g, '');
    const binary = atob(cleanB64);
    const len = binary.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i += 1) bytes[i] = binary.charCodeAt(i);

    const pdfjsLib = await import('pdfjs-dist');
    const workerUrl = new URL('pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url);
    if (pdfjsLib?.GlobalWorkerOptions && !pdfjsLib.GlobalWorkerOptions.workerSrc) {
      pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl.href;
    }
    const pdfDoc = await pdfjsLib.getDocument({ data: bytes, isEvalSupported: false }).promise;
    const page = await pdfDoc.getPage(1);
    const vp0 = page.getViewport({ scale: 1 });
    const scale = Math.max(0.35, Math.min(1.2, maxWidthPx / Math.max(1, vp0.width)));
    const vp = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(vp.width));
    canvas.height = Math.max(1, Math.round(vp.height));
    const ctx = canvas.getContext('2d');
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    const url = canvas.toDataURL('image/jpeg', 0.85);
    try { await pdfDoc.destroy(); } catch {}
    return url;
  } catch {
    return '';
  }
}

/**
 * Sinkronkan seluruh thumbnail mini pada container (skala responsif + lazy hydration dari Cloud/Cache).
 */
export function mountMiniThumbLifecycle(container, {
  renderFreshThumbHtml = null,
  hydrateItem = null,
  onCalibrateQr = null
} = {}) {
  if (!container) return;

  if (container._miniThumbObserver) {
    try { container._miniThumbObserver.disconnect(); } catch {}
    container._miniThumbObserver = null;
  }
  if (container._miniThumbResizeObserver) {
    try { container._miniThumbResizeObserver.disconnect(); } catch {}
    container._miniThumbResizeObserver = null;
  }

  const stages = [...container.querySelectorAll('.doc-mini-thumb-stage')];
  if (stages.length === 0) return;

  const syncAll = () => {
    container.querySelectorAll('.doc-mini-thumb-stage').forEach((st) => {
      resizeMiniThumbSlot(st);
    });
  };

  requestAnimationFrame(() => {
    syncAll();
    if (typeof onCalibrateQr === 'function') {
      try { onCalibrateQr(container); } catch {}
    }
    requestAnimationFrame(syncAll);
  });

  if (typeof ResizeObserver !== 'undefined') {
    const ro = new ResizeObserver(() => syncAll());
    const gridEl = container.querySelector('.doc-preview-cards-grid') || container;
    ro.observe(gridEl);
    container._miniThumbResizeObserver = ro;
  }

  const pendingHydrate = stages.filter((el) => el.dataset.needsHydrate === '1');
  if (pendingHydrate.length === 0 || (typeof hydrateItem !== 'function' && typeof renderFreshThumbHtml !== 'function')) {
    return;
  }

  const activeIds = new Set();
  const queue = [];
  let running = 0;

  const processNext = () => {
    while (running < 2 && queue.length > 0) {
      const stageEl = queue.shift();
      const id = stageEl?.dataset?.miniDocId;
      if (!id || !document.body.contains(stageEl) || stageEl.dataset.needsHydrate !== '1') continue;

      running += 1;
      (async () => {
        try {
          const item = typeof hydrateItem === 'function' ? await hydrateItem(id) : null;
          if (!item || !document.body.contains(stageEl)) return;

          const slotEl = stageEl.querySelector('.doc-mini-paper-slot');
          if (!slotEl) return;

          const hasHtmlBody = Boolean(
            item.smartPagesSnapshot?.pages?.length ||
            item.documentSnapshot?.blocks?.length ||
            item.document?.blocks?.length ||
            item.uploadedDocx
          );

          if (!hasHtmlBody && item.archivedPdfBase64) {
            const imgUrl = await renderFirstPdfPageToImageUrl(item.archivedPdfBase64);
            if (imgUrl && document.body.contains(slotEl)) {
              slotEl.innerHTML = `<img src="${imgUrl}" alt="Pratinjau Dokumen" class="doc-mini-pdf-img" loading="lazy" />`;
              stageEl.dataset.needsHydrate = '0';
              resizeMiniThumbSlot(stageEl);
              return;
            }
          }

          if (typeof renderFreshThumbHtml === 'function') {
            const fresh = renderFreshThumbHtml(item);
            if (fresh?.html && document.body.contains(slotEl)) {
              slotEl.innerHTML = `<div class="doc-mini-paper-scale">${fresh.html}</div>`;
              if (fresh.sheetW) stageEl.style.setProperty('--sheet-w-mm', String(fresh.sheetW));
              if (fresh.sheetH) stageEl.style.setProperty('--sheet-h-mm', String(fresh.sheetH));
              stageEl.dataset.needsHydrate = '0';
              resizeMiniThumbSlot(stageEl);
              if (typeof onCalibrateQr === 'function') {
                try { onCalibrateQr(stageEl, item); } catch {}
              }
            }
          }
        } catch {
          // Biarkan fallback mini tetap terlihat jika cloud gagal
        } finally {
          activeIds.delete(id);
          running -= 1;
          processNext();
        }
      })();
    }
  };

  const enqueueStage = (stageEl) => {
    const id = stageEl?.dataset?.miniDocId;
    if (!id || activeIds.has(id) || stageEl.dataset.needsHydrate !== '1') return;
    activeIds.add(id);
    queue.push(stageEl);
    processNext();
  };

  if (typeof IntersectionObserver !== 'undefined') {
    const io = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (entry.isIntersecting) {
          io.unobserve(entry.target);
          enqueueStage(entry.target);
        }
      });
    }, { rootMargin: '160px 0px' });
    pendingHydrate.forEach((el) => io.observe(el));
    container._miniThumbObserver = io;
  } else {
    pendingHydrate.slice(0, 8).forEach(enqueueStage);
  }
}
