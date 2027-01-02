/**
 * js/ui/cursorHoverEffect.js
 * Efek hover interaktif berbasis titik awal sentuhan kursor (cursor-origin radial fill).
 * Warna dan bentuk sudut berubah mulus mengikuti posisi masuk & keluar kursor.
 */

const TARGET_SELECTOR = [
  '.hub2-app-card',
  '.hub2-shortcut-tile',
  '.hub2-icon-btn',
  '.hub2-dots-btn',
  '.hub2-user-btn',
  '#app-module-nav .nav-tab',
  '.hdr-hub-launcher-btn',
  '.hdr-icon-btn',
  '#header-btn-cert-portal',
  '#header-btn-case-portal',
  '.nav-overflow-btn',
  '.sh-nav-item',
  '.sh-mobile-tab',
  '.api2-primary-btn',
  '.api2-action-btn',
  '.api2-icon-btn',
  '.api2-back-btn',
  '.api2-view-btn',
  '.stats-outline-btn',
  '.cpro-nav-item',
  '.cpro-back-word-btn',
  '.btn.btn-primary',
  '.btn.btn-secondary'
].join(',');

const SKIP_SELECTOR = [
  '[disabled]',
  '[aria-disabled="true"]',
  '.is-disabled',
  '.cert-canvas-stage',
  '.smart-word-page',
  '[contenteditable="true"]'
].join(',');

let initialized = false;
let activeTarget = null;
let rafId = 0;
let pendingMoveEvent = null;

function prefersReducedMotion() {
  try {
    return typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches;
  } catch {
    return false;
  }
}

function resolveTarget(node) {
  if (!(node instanceof Element)) return null;
  const el = node.closest(TARGET_SELECTOR);
  if (!el) return null;
  if (el.matches(SKIP_SELECTOR)) return null;
  if (el.closest('.cert-canvas-stage, .smart-word-page')) return null;
  return el;
}

function applyOriginVars(el, clientX, clientY) {
  const rect = el.getBoundingClientRect();
  if (rect.width <= 0 || rect.height <= 0) return;

  const x = Math.max(0, Math.min(rect.width, clientX - rect.left));
  const y = Math.max(0, Math.min(rect.height, clientY - rect.top));
  const maxDistX = Math.max(x, rect.width - x);
  const maxDistY = Math.max(y, rect.height - y);
  const radius = Math.hypot(maxDistX, maxDistY) * 1.12;

  el.style.setProperty('--fx-x', `${x.toFixed(1)}px`);
  el.style.setProperty('--fx-y', `${y.toFixed(1)}px`);
  el.style.setProperty('--fx-r', `${Math.ceil(radius)}px`);
}

function deactivate(el, clientX, clientY) {
  if (!el) return;
  if (typeof clientX === 'number' && typeof clientY === 'number') {
    applyOriginVars(el, clientX, clientY);
  }
  el.classList.remove('fx-is-hot');
}

export function initCursorHoverEffect() {
  if (initialized || typeof document === 'undefined') return;
  initialized = true;

  if (prefersReducedMotion()) return;

  document.addEventListener('pointerover', (e) => {
    if (e.pointerType !== 'mouse' && e.pointerType !== 'pen') return;
    const next = resolveTarget(e.target);
    if (next === activeTarget) return;

    if (activeTarget) {
      deactivate(activeTarget, e.clientX, e.clientY);
      activeTarget = null;
    }

    if (!next) return;
    activeTarget = next;
    next.classList.add('fx-origin');
    applyOriginVars(next, e.clientX, e.clientY);

    // Paksa reflow ringan sekali saat baru masuk agar gelombang mulai tepat dari titik sentuh
    void next.offsetWidth;
    next.classList.add('fx-is-hot');
  }, { passive: true });

  document.addEventListener('pointermove', (e) => {
    if (!activeTarget || (e.pointerType !== 'mouse' && e.pointerType !== 'pen')) return;
    pendingMoveEvent = e;
    if (rafId) return;
    rafId = requestAnimationFrame(() => {
      rafId = 0;
      const ev = pendingMoveEvent;
      pendingMoveEvent = null;
      if (ev && activeTarget) {
        applyOriginVars(activeTarget, ev.clientX, ev.clientY);
      }
    });
  }, { passive: true });

  document.addEventListener('pointerout', (e) => {
    if (!activeTarget) return;
    const related = e.relatedTarget instanceof Node ? e.relatedTarget : null;
    if (related && activeTarget.contains(related)) return;
    deactivate(activeTarget, e.clientX, e.clientY);
    activeTarget = null;
  }, { passive: true });

  document.addEventListener('pointerdown', (e) => {
    const el = resolveTarget(e.target);
    if (!el || (e.pointerType !== 'mouse' && e.pointerType !== 'pen')) return;
    el.classList.add('fx-origin');
    applyOriginVars(el, e.clientX, e.clientY);
  }, { passive: true });

  window.addEventListener('blur', () => {
    if (activeTarget) {
      deactivate(activeTarget);
      activeTarget = null;
    }
  });
}
