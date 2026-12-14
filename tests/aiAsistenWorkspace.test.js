import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

import {
  loadAiWorkspaceUiPrefs,
  saveAiWorkspaceUiPrefs,
  renderRichMarkdownHtml,
  AIWS_RIGHT_QUICK_ACTIONS
} from '../js/ui/aiChatWorkspaceUi.js';

test('aiChatWorkspaceUi: renderRichMarkdownHtml merender heading, list, tabel scroll, code block, & aman XSS', () => {
  const md = [
    '# Judul Laporan',
    '',
    'Paragraf dengan **tebal**, *miring*, dan `kode_inline` serta [Tautan](https://example.com).',
    '',
    '- Poin satu',
    '- Poin dua',
    '',
    '1. Langkah pertama',
    '2. Langkah kedua',
    '',
    '| Kolom A | Kolom B |',
    '| --- | --- |',
    '| Data 1 | <script>alert(1)</script> |',
    '',
    '```js',
    'const total = 100;',
    '```'
  ].join('\n');

  const html = renderRichMarkdownHtml(md);
  assert.ok(html.includes('<h2 class="aiws-md-h aiws-md-h1">Judul Laporan</h2>'));
  assert.ok(html.includes('<strong>tebal</strong>'));
  assert.ok(html.includes('<em>miring</em>'));
  assert.ok(html.includes('<code>kode_inline</code>'));
  assert.ok(html.includes('href="https://example.com"'));
  assert.ok(html.includes('<ul class="aiws-md-list"><li>Poin satu</li><li>Poin dua</li></ul>'));
  assert.ok(html.includes('<ol class="aiws-md-list is-ordered"><li>Langkah pertama</li><li>Langkah kedua</li></ol>'));
  assert.ok(html.includes('<div class="aiws-table-scroll"><table class="aiws-md-table">'));
  assert.ok(!html.includes('<script>alert(1)</script>'), 'Skrip berbahaya wajib di-escape');
  assert.ok(html.includes('&lt;script&gt;alert(1)&lt;/script&gt;'));
  assert.ok(html.includes('data-copy-code="1"'));
  assert.ok(html.includes('const total = 100;'));
});

test('aiChatWorkspaceUi: preferensi UI lokal AI Asisten default rightPanelOpen=false & menyimpan widthMode/focusMode', () => {
  const prevStorage = globalThis.localStorage;
  const mem = new Map();
  globalThis.localStorage = {
    getItem: (k) => mem.get(k) ?? null,
    setItem: (k, v) => { mem.set(k, String(v)); }
  };

  try {
    const def = loadAiWorkspaceUiPrefs();
    assert.equal(def.rightPanelOpen, false, 'Panel kanan wajib tertutup secara default');
    assert.equal(def.sidebarCollapsed, false);
    assert.equal(def.widthMode, 'normal');
    assert.equal(def.focusMode, false);

    saveAiWorkspaceUiPrefs({
      sidebarCollapsed: true,
      rightPanelOpen: true,
      widthMode: 'wide',
      focusMode: true
    });
    const reloaded = loadAiWorkspaceUiPrefs();
    assert.deepEqual(reloaded, {
      sidebarCollapsed: true,
      rightPanelOpen: true,
      widthMode: 'wide',
      focusMode: true
    });
  } finally {
    globalThis.localStorage = prevStorage;
  }
});

test('aiChatWorkspaceUi & aiChatWorkspace: panel aksi cepat lengkap & isolasi penuh .aiws-page vs Word Pro drawer', () => {
  assert.ok(AIWS_RIGHT_QUICK_ACTIONS.length >= 6);
  const ids = new Set(AIWS_RIGHT_QUICK_ACTIONS.map(a => a.id));
  assert.ok(ids.has('new_letter') && ids.has('revise_doc') && ids.has('summarize') && ids.has('puebi'));

  const chatSrc = fs.readFileSync(path.resolve('js/ui/aiChatWorkspace.js'), 'utf8');
  assert.match(chatSrc, /aichat-mount-root/);
  assert.match(chatSrc, /aichat-page-shell aiws-page/);
  assert.match(chatSrc, /toggle-sidebar-collapse/);
  assert.match(chatSrc, /toggle-width-mode/);
  assert.match(chatSrc, /toggle-focus-mode/);
  assert.match(chatSrc, /toggle-right-panel/);
  assert.match(chatSrc, /toggle-settings-sheet/);

  const cssSrc = fs.readFileSync(path.resolve('css/enterprise-redesign.css'), 'utf8');
  assert.match(cssSrc, /\.aichat-page-shell\.aiws-page\b/);
  assert.match(cssSrc, /@media\s*\(max-width:\s*767px\)/);
  assert.match(cssSrc, /@media\s*\(prefers-reduced-motion:\s*reduce\)/);
});
