import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

import {
  loadPersistedViewMode,
  persistViewMode,
  buildViewModeToggleHtml,
  computeMiniPaperMetrics,
  buildMiniatureDocumentThumbHtml,
  resizeMiniThumbSlot
} from '../js/ui/documentThumbnailHelper.js';
import {
  renderReadOnlyDocumentHtml,
  buildDocumentMiniThumbSpec
} from '../js/ui/outgoingLettersView.js';
import {
  hasMeaningfulSmartContent,
  pickPreferredSmartDraft
} from '../js/state.js';

const ROOT = path.resolve('.');

test('view mode persistence normalizes card/grid vs list and keeps isolated keys', () => {
  const keyOut = 'test_view_mode_out_' + Date.now();
  const keyVault = 'test_view_mode_vault_' + Date.now();

  assert.equal(loadPersistedViewMode(keyOut, 'card'), 'card');
  assert.equal(persistViewMode(keyOut, 'list'), 'list');
  assert.equal(loadPersistedViewMode(keyOut, 'card'), 'list');
  assert.equal(persistViewMode(keyOut, 'grid'), 'card');
  assert.equal(loadPersistedViewMode(keyOut, 'list'), 'card');

  assert.equal(loadPersistedViewMode(keyVault, 'list'), 'list');
});

test('buildViewModeToggleHtml outputs List and Card buttons with expected active state', () => {
  const htmlList = buildViewModeToggleHtml({ activeMode: 'list', attrName: 'data-out-view' });
  assert.match(htmlList, /data-out-view="list"/);
  assert.match(htmlList, /data-out-view="card"/);
  assert.match(htmlList, /doc-vault-view-btn is-active" data-out-view="list"/);

  const htmlCard = buildViewModeToggleHtml({ activeMode: 'card', attrName: 'data-vault-view' });
  assert.match(htmlCard, /doc-vault-view-btn is-active" data-vault-view="card"/);
});

test('computeMiniPaperMetrics supports A4/F4/Letter/Legal in portrait and landscape', () => {
  assert.deepEqual(computeMiniPaperMetrics('a4', 'portrait'), { sheetW: 210, sheetH: 297, isLandscape: false });
  assert.deepEqual(computeMiniPaperMetrics('a4', 'landscape'), { sheetW: 297, sheetH: 210, isLandscape: true });
  assert.deepEqual(computeMiniPaperMetrics('f4', 'portrait'), { sheetW: 215, sheetH: 330, isLandscape: false });
  assert.deepEqual(computeMiniPaperMetrics('letter', 'landscape'), { sheetW: 279.4, sheetH: 215.9, isLandscape: true });
});

test('buildMiniatureDocumentThumbHtml wraps scaled page markup with multi-page badge', () => {
  const html = buildMiniatureDocumentThumbHtml({
    renderedHtml: '<div class="smart-paper-sheet paper-f4">Isi Surat</div>',
    paperSize: 'f4',
    orientation: 'portrait',
    totalPages: 4,
    docId: 'doc-99',
    needsHydrate: true
  });

  assert.match(html, /class="doc-mini-thumb-stage"/);
  assert.match(html, /data-mini-doc-id="doc-99"/);
  assert.match(html, /data-needs-hydrate="1"/);
  assert.match(html, /--sheet-w-mm:215;--sheet-h-mm:330/);
  assert.match(html, /1 \/ 4 Hal/);
  assert.match(html, /doc-mini-paper-slot/);
  assert.match(html, /doc-mini-paper-scale/);
});

test('renderReadOnlyDocumentHtml with firstPageOnly renders page 1 content only and keeps total page count', () => {
  const sampleItem = {
    id: 'out-mini-test-1',
    title: 'Surat Keterangan Aktif',
    nomorSurat: '421.3/009/SMKITA/XII/2026',
    recipientName: 'Siti Aminah',
    tanggalSurat: '14 Desember 2026',
    smartPagesSnapshot: {
      letterOptions: { paperSize: 'f4', orientation: 'portrait', showKop: true },
      pages: [
        { id: 'p1', html: '<h2 class="smart-doc-title">SURAT KETERANGAN</h2><p>Halaman pertama berisi detail siswa.</p>' },
        { id: 'p2', html: '<p>HALAMAN KEDUA RAHASIA</p>' },
        { id: 'p3', html: '<p>HALAMAN KETIGA LAMPIRAN</p>' }
      ]
    }
  };

  const fullHtml = renderReadOnlyDocumentHtml(sampleItem, { firstPageOnly: false });
  assert.match(fullHtml, /Halaman pertama berisi detail siswa/);
  assert.match(fullHtml, /HALAMAN KEDUA RAHASIA/);
  assert.match(fullHtml, /HALAMAN KETIGA LAMPIRAN/);

  const thumbSpec = buildDocumentMiniThumbSpec(sampleItem, { badgeText: 'PDF 1:1' });
  assert.equal(thumbSpec.paperSize, 'f4');
  assert.equal(thumbSpec.orientation, 'portrait');
  assert.equal(thumbSpec.totalPages, 3);
  assert.match(thumbSpec.renderedHtml, /data-total-pages="3"/);
  assert.match(thumbSpec.renderedHtml, /Halaman pertama berisi detail siswa/);
  assert.doesNotMatch(thumbSpec.renderedHtml, /HALAMAN KEDUA RAHASIA/);
  assert.doesNotMatch(thumbSpec.renderedHtml, /HALAMAN KETIGA LAMPIRAN/);
});

test('resizeMiniThumbSlot calculates proportional scale without overflow', () => {
  const stylesWritten = {};
  const paper = {
    offsetWidth: 794,
    offsetHeight: 1123,
    style: {}
  };
  const slot = {
    style: {
      setProperty(k, v) { stylesWritten[k] = v; }
    },
    querySelector(sel) {
      if (sel === '.smart-paper-sheet') return paper;
      return null;
    }
  };
  const stage = {
    clientWidth: 260,
    clientHeight: 320,
    style: {
      getPropertyValue(prop) {
        if (prop === '--sheet-w-mm') return '210';
        if (prop === '--sheet-h-mm') return '297';
        return '';
      }
    },
    querySelector(sel) {
      if (sel === '.doc-mini-paper-slot') return slot;
      return null;
    }
  };

  resizeMiniThumbSlot(stage);
  const scale = Number(stylesWritten['--mini-scale']);
  assert.ok(scale > 0.2 && scale < 0.35, `Expected scale around 0.26, got ${scale}`);
  assert.ok(parseInt(slot.style.width, 10) <= 236);
  assert.ok(parseInt(slot.style.height, 10) <= 296);
  assert.match(paper.style.transform, /^scale\(/);
});

test('Surat Keluar, Gudang Surat, and CSS include dual List/Card views and miniature preview styles', () => {
  const outgoingSrc = fs.readFileSync(path.join(ROOT, 'js/ui/outgoingLettersView.js'), 'utf8');
  const vaultSrc = fs.readFileSync(path.join(ROOT, 'js/ui/vaultView.js'), 'utf8');
  const cssSrc = fs.readFileSync(path.join(ROOT, 'css/app.css'), 'utf8');

  assert.match(outgoingSrc, /data-out-view/);
  assert.match(outgoingSrc, /outgoing-cards-grid/);
  assert.match(outgoingSrc, /buildOutgoingMiniThumbSpec/);
  assert.match(outgoingSrc, /mountMiniThumbLifecycle/);

  assert.match(vaultSrc, /data-vault-view/);
  assert.match(vaultSrc, /doc-preview-cards-grid vault-cards-grid/);
  assert.match(vaultSrc, /buildVaultMiniThumbPayload/);
  assert.match(vaultSrc, /syncVaultMiniThumbnails/);

  assert.match(cssSrc, /\.doc-preview-cards-grid/);
  assert.match(cssSrc, /\.doc-mini-thumb-stage/);
  assert.match(cssSrc, /\.doc-mini-paper-slot/);
  assert.match(cssSrc, /\.doc-mini-paper-scale\s+\.smart-paper-sheet/);
});

test('hasMeaningfulSmartContent and pickPreferredSmartDraft preserve newer Word Pro edits across reloads', () => {
  const olderCloudDoc = {
    pages: [{ id: 'p1', html: '<p>Surat Lama Sebelumnya</p>' }],
    isBlankDraft: false,
    updatedAt: '2026-12-14T10:00:00.000Z'
  };
  const newerLocalDoc = {
    pages: [{ id: 'p1', html: '<p>Surat Balasan Wawancara Penelitian</p>' }],
    isBlankDraft: false,
    updatedAt: '2026-12-14T10:05:00.000Z'
  };
  const clearedBlankDoc = {
    pages: [{ id: 'p1', html: '<p><br></p>' }],
    isBlankDraft: true,
    updatedAt: '2026-12-14T10:10:00.000Z'
  };

  assert.equal(hasMeaningfulSmartContent(newerLocalDoc), true);
  assert.equal(hasMeaningfulSmartContent(clearedBlankDoc), false);

  // Local work edited just before F5 must beat older cloud work
  assert.equal(pickPreferredSmartDraft(olderCloudDoc, newerLocalDoc), newerLocalDoc);
  // Newer explicit "Kosongkan Kertas" reset must win so canvas stays empty on refresh
  assert.equal(pickPreferredSmartDraft(olderCloudDoc, clearedBlankDoc), clearedBlankDoc);
  // Non-blank remote beats stale blank without timestamp
  assert.equal(pickPreferredSmartDraft(olderCloudDoc, { pages: [{ html: '<p><br></p>' }], isBlankDraft: true }), olderCloudDoc);
});
