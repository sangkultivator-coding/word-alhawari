import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

import { attachCanvasPinchAndWheelZoom } from '../js/ui/workspaceShellHelper.js';
import { WORD_PRO_SHORTCUT_LIST, ABOUT_GUIDE_SECTIONS } from '../js/ui/aboutView.js';

function createMockDeskEl() {
  const listeners = new Map();
  return {
    isConnected: true,
    scrollLeft: 0,
    scrollTop: 0,
    getBoundingClientRect: () => ({ left: 0, top: 0, width: 900, height: 700 }),
    addEventListener(type, fn) {
      listeners.set(type, fn);
    },
    removeEventListener(type) {
      listeners.delete(type);
    },
    emit(type, ev) {
      const fn = listeners.get(type);
      if (fn) fn(ev);
    }
  };
}

test('attachCanvasPinchAndWheelZoom mendukung Ctrl+Scroll / Trackpad Pinch tanpa men-zoom browser', () => {
  const deskEl = createMockDeskEl();
  const hudEl = { textContent: '', classList: { remove() {}, add() {} } };
  let zoom = 1;

  const cleanup = attachCanvasPinchAndWheelZoom({
    deskEl,
    hudEl,
    minZoom: 0.3,
    maxZoom: 2.0,
    getZoom: () => zoom,
    onZoomChange: (z) => { zoom = z; }
  });

  let prevented = false;
  deskEl.emit('wheel', {
    ctrlKey: true,
    deltaY: -40,
    deltaMode: 0,
    clientX: 450,
    clientY: 350,
    preventDefault() { prevented = true; },
    stopPropagation() {}
  });

  assert.equal(prevented, true, 'Ctrl+Wheel harus memanggil preventDefault agar tidak men-zoom browser');
  assert.ok(zoom > 1, `Zoom in harus > 1, didapat ${zoom}`);
  assert.match(hudEl.textContent, /%$/);

  deskEl.emit('wheel', {
    ctrlKey: true,
    deltaY: 80,
    deltaMode: 0,
    clientX: 450,
    clientY: 350,
    preventDefault() {},
    stopPropagation() {}
  });
  assert.ok(zoom < 1.1, 'Zoom out Ctrl+Scroll harus mengecilkan skala kembali');
  cleanup();
});

test('Halaman About & Shortcut Keyboard Word Pro lengkap dan terhubung di navigasi', () => {
  assert.ok(WORD_PRO_SHORTCUT_LIST.some(s => /Ctrl \+ N/i.test(s.keys) && /Dokumen Baru/i.test(s.action)));
  assert.ok(WORD_PRO_SHORTCUT_LIST.some(s => /Ctrl \+ S/i.test(s.keys)));
  assert.ok(WORD_PRO_SHORTCUT_LIST.some(s => /Cubit 2 Jari/i.test(s.keys)));
  assert.ok(WORD_PRO_SHORTCUT_LIST.some(s => /F1/i.test(s.keys)));

  const ids = new Set(ABOUT_GUIDE_SECTIONS.map(s => s.id));
  for (const requiredId of ['word-pro', 'outgoing-qr', 'ai-copilot', 'mail-merge', 'vaults-drive', 'faq']) {
    assert.ok(ids.has(requiredId), `Section "${requiredId}" wajib tersedia di About`);
  }

  const indexHtml = fs.readFileSync(path.resolve('index.html'), 'utf8');
  const mainJs = fs.readFileSync(path.resolve('js/main.js'), 'utf8');
  const smartWordJs = fs.readFileSync(path.resolve('js/ui/smartWordCanvas.js'), 'utf8');
  const wordJs = fs.readFileSync(path.resolve('js/ui/wordCanvas.js'), 'utf8');

  assert.match(indexHtml, /data-tab="about"/);
  assert.match(mainJs, /renderAboutView/);
  assert.match(mainJs, /case 'about':/);
  assert.match(smartWordJs, /attachCanvasPinchAndWheelZoom/);
  assert.match(smartWordJs, /key === 'n'/);
  assert.match(wordJs, /attachCanvasPinchAndWheelZoom/);
  assert.match(wordJs, /key === 'n'/);
});
