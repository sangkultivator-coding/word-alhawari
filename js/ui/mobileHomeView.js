/**
 * js/ui/mobileHomeView.js - Beranda Mobile Super-App AI DocBuilder
 * Sapaan cerdas, pencarian global dokumen/surat/folder, grid menu cepat 4x2,
 * daftar dokumen terbaru, serta ringkasan sinkronisasi Google Drive.
 */

import { store } from '../state.js';
import { uiIcon } from './icons.js';
import { getPendingAccLetters } from '../auth/permissions.js';
import {
  DEFAULT_STORAGE_CAPACITY_GB,
  BYTES_PER_GB,
  computeGeneralDocsStats,
  computeStorageCapacityMetrics,
  formatGeneralDocSize,
  formatStorageCapacitySize,
  getGeneralDocTypeMeta
} from '../letters/generalDocs.js';
import { scoreSmartRecord } from '../utils/smartSearch.js';

function escapeHtml(str = '') {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getGreetingByHour(date = new Date()) {
  const h = date.getHours();
  if (h < 11) return 'Selamat Pagi';
  if (h < 15) return 'Selamat Siang';
  if (h < 19) return 'Selamat Sore';
  return 'Selamat Malam';
}

function formatCompactTime(val = '') {
  const s = String(val || '').trim();
  if (!s) return 'Baru saja';
  const d = new Date(s.length === 10 ? `${s}T00:00:00` : s);
  if (Number.isNaN(d.getTime())) return s;
  const now = new Date();
  const isToday = d.toDateString() === now.toDateString();
  const yest = new Date(now);
  yest.setDate(now.getDate() - 1);
  const timeStr = d.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }).replace(':', '.');
  if (isToday) return `Hari ini, ${timeStr}`;
  if (d.toDateString() === yest.toDateString()) return `Kemarin, ${timeStr}`;
  return d.toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' });
}

function collectRecentFeed({ generalDocs = [], outgoing = [] }) {
  const feed = [];
  for (const doc of generalDocs) {
    if (!doc) continue;
    const meta = getGeneralDocTypeMeta(doc.fileKind, doc.fileName);
    feed.push({
      id: doc.id,
      tab: 'doc-vault',
      title: doc.fileName || doc.judul || 'Dokumen Gudang',
      subTitle: `${formatCompactTime(doc.uploadedAt || doc.createdAt)} • ${formatGeneralDocSize(doc.fileSizeBytes)}`,
      sortTime: new Date(doc.uploadedAt || doc.createdAt || 0).getTime() || 0,
      badgeCode: meta.extLabel.slice(0, 3),
      badgeCls: meta.badgeClass || 'is-other',
      thumbDataUrl: doc.fileKind === 'image' ? (doc.thumbDataUrl || '') : ''
    });
  }
  for (const out of outgoing) {
    if (!out) continue;
    feed.push({
      id: out.id,
      tab: 'outgoing',
      title: out.title || out.nomorSurat || 'Surat Keluar',
      subTitle: `${formatCompactTime(out.recordedAt || out.createdAt || out.tanggalSurat || out.date)} • ${out.nomorSurat || 'Surat Resmi'}`,
      sortTime: new Date(out.recordedAt || out.createdAt || out.tanggalSurat || out.date || 0).getTime() || 0,
      badgeCode: 'W',
      badgeCls: 'is-word',
      thumbDataUrl: ''
    });
  }
  feed.sort((a, b) => b.sortTime - a.sortTime);
  return feed.slice(0, 4);
}

function searchAllWorkspaceItems(query, { generalDocs = [], outgoing = [], incoming = [], vault = [] }) {
  const q = String(query || '').trim();
  if (!q) return [];
  const scoredHits = [];

  for (const d of generalDocs) {
    const score = scoreSmartRecord(d, q, item => [
      { value: item.judul || '', weight: 4.5, isPrimary: true },
      { value: item.fileName || '', weight: 3.4, isPrimary: true },
      { value: item.folder || '', weight: 2.6 },
      { value: item.kodeDokumen || '', weight: 3.0 },
      { value: item.kategori || '', weight: 2.0 },
      { value: Array.isArray(item.tags) ? item.tags.join(' ') : (item.tags || ''), weight: 1.8 }
    ]);
    if (score > 0) {
      const meta = getGeneralDocTypeMeta(d.fileKind, d.fileName);
      scoredHits.push({
        score,
        tab: 'doc-vault',
        title: d.judul || d.fileName,
        sub: `Gudang File${d.folder ? ` • ${d.folder}` : ''} • ${formatGeneralDocSize(d.fileSizeBytes)}`,
        badgeCode: meta.extLabel.slice(0, 3),
        badgeCls: meta.badgeClass || 'is-other'
      });
    }
  }
  for (const o of outgoing) {
    const score = scoreSmartRecord(o, q, item => [
      { value: item.title || '', weight: 4.5, isPrimary: true },
      { value: item.recipientName || item.recipient || '', weight: 4.2, isPrimary: true },
      { value: item.perihal || '', weight: 2.8, isPrimary: true },
      { value: item.nomorSurat || '', weight: 3.0 },
      { value: item.typeCode || '', weight: 1.8 }
    ]);
    if (score > 0) {
      scoredHits.push({
        score,
        tab: 'outgoing',
        title: o.title || o.nomorSurat || 'Surat Keluar',
        sub: `Surat Keluar • ${o.nomorSurat || '-'}`,
        badgeCode: 'W',
        badgeCls: 'is-word'
      });
    }
  }
  for (const inc of incoming) {
    const score = scoreSmartRecord(inc, q, item => [
      { value: item.namaSurat || '', weight: 4.5, isPrimary: true },
      { value: item.pengirim || '', weight: 3.2, isPrimary: true },
      { value: item.kodeSurat || '', weight: 3.4 },
      { value: item.nomorSuratAsli || '', weight: 2.5 },
      { value: item.kategori || '', weight: 1.8 }
    ]);
    if (score > 0) {
      scoredHits.push({
        score,
        tab: 'incoming',
        title: inc.namaSurat || 'Surat Masuk',
        sub: `Surat Masuk • ${inc.pengirim || '-'}`,
        badgeCode: 'IN',
        badgeCls: 'is-pdf'
      });
    }
  }
  for (const v of vault) {
    const vTitle = v.title || v.name || 'Template Surat';
    const score = scoreSmartRecord(v, q, item => [
      { value: item.title || item.name || '', weight: 4.5, isPrimary: true },
      { value: item.perihal || '', weight: 2.6, isPrimary: true },
      { value: item.category || '', weight: 2.0 },
      { value: item.nomorSurat || '', weight: 1.8 }
    ]);
    if (score > 0) {
      scoredHits.push({
        score,
        tab: 'vault',
        title: vTitle,
        sub: `Gudang Surat • ${v.category || 'Template'}`,
        badgeCode: 'DOC',
        badgeCls: 'is-word'
      });
    }
  }
  scoredHits.sort((a, b) => b.score - a.score);
  return scoredHits.slice(0, 6);
}

export function renderMobileHomeView(container, { onNavigateTab, onOpenMenuSheet, onEnterKasus } = {}) {
  const st = (typeof store?.getState === 'function' ? store.getState() : {}) || {};
  const user = st.authUser || null;
  const school = (typeof store?.getSchoolProfile === 'function' ? store.getSchoolProfile() : st.schoolProfile) || {};
  const generalDocs = Array.isArray(st.generalDocuments) ? st.generalDocuments : [];
  const outgoing = Array.isArray(st.outgoingLetters) ? st.outgoingLetters : [];
  const incoming = Array.isArray(st.incomingLetters) ? st.incomingLetters : [];
  const vault = Array.isArray(st.letterVault) ? st.letterVault : [];

  const stats = computeGeneralDocsStats(generalDocs);
  const pendingAccCount = getPendingAccLetters(outgoing).length;
  const incomingCount = incoming.length;
  const totalItems = stats.total + outgoing.length;
  const configuredCapGb = (() => {
    const pVal = Number(school?.storageCapacityGb);
    if (Number.isFinite(pVal) && pVal > 0) return pVal;
    try {
      if (typeof localStorage !== 'undefined') {
        const lsVal = Number(localStorage.getItem('doc_vault_storage_quota_gb_v1'));
        if (Number.isFinite(lsVal) && lsVal > 0) return lsVal;
      }
    } catch {}
    return DEFAULT_STORAGE_CAPACITY_GB;
  })();
  const liveDriveQuota = st.driveStatus?.storageQuota?.limitBytes > 0
    ? st.driveStatus.storageQuota
    : null;
  const storageCap = computeStorageCapacityMetrics({
    generalDocs,
    incomingLetters: incoming,
    totalCapacityBytes: configuredCapGb * BYTES_PER_GB,
    liveDriveQuota
  });
  const driveBarWidthPct = storageCap.usedBytes > 0 ? Math.max(2, Math.min(100, storageCap.usedPercent)) : 0;
  const greeting = getGreetingByHour(new Date());
  const displayName = String(user?.displayName || user?.username || 'Administrator').split(' ')[0];
  const recentFeed = collectRecentFeed({ generalDocs, outgoing });
  const isKepsek = user?.role === 'kepsek';

  const kpiCards = [
    {
      tab: 'acc-queue',
      label: 'Antrean ACC',
      value: pendingAccCount,
      sub: pendingAccCount > 0 ? 'Perlu tinjau' : 'Semua aman',
      tone: pendingAccCount > 0 ? 'is-alert' : 'is-slate',
      icon: uiIcon('shieldCheck', 16)
    },
    {
      tab: 'doc-vault',
      label: 'Gudang File',
      value: stats.total,
      sub: formatGeneralDocSize(stats.totalBytes),
      tone: 'is-mint',
      icon: uiIcon('folder', 16)
    },
    {
      tab: 'incoming',
      label: 'Surat Masuk',
      value: incomingCount,
      sub: 'Arsip masuk',
      tone: 'is-sky',
      icon: uiIcon('inbox', 16)
    },
    {
      tab: 'outgoing',
      label: 'Surat Keluar',
      value: outgoing.length,
      sub: 'Terdaftar',
      tone: 'is-slate',
      icon: uiIcon('sendOut', 16)
    }
  ];

  const quickTiles = [
    { id: isKepsek ? 'acc-queue' : 'smart-canvas', label: isKepsek ? 'Tinjau ACC' : 'Buat Surat', icon: uiIcon('filePlus', 21), highlight: true, badge: 0 },
    { id: 'incoming', label: 'Surat Masuk', icon: uiIcon('inbox', 21), highlight: false, badge: incomingCount },
    { id: 'outgoing', label: 'Surat Keluar', icon: uiIcon('sendOut', 21), highlight: false, badge: 0 },
    { id: 'vault', label: 'Gudang Surat', icon: uiIcon('layers', 21), highlight: false, badge: 0 },
    { id: 'doc-vault', label: 'Gudang File', icon: uiIcon('folder', 21), highlight: false, badge: 0 },
    { id: 'mail-merge', label: 'Mail Merge', icon: uiIcon('spreadsheet', 21), highlight: false, badge: 0 },
    { id: 'acc-queue', label: 'Antrean ACC', icon: uiIcon('shieldCheck', 21), highlight: false, badge: pendingAccCount },
    { id: 'ai-chat', label: 'AI Asisten', icon: uiIcon('sparkle', 21), highlight: false, badge: 0 }
  ];

  const secondaryLinks = [
    { tab: '__kasus__', label: 'Kasus Siswa', icon: uiIcon('userCheck', 14) },
    { tab: 'analytics', label: 'Statistik & Laporan', icon: uiIcon('barChart', 14) },
    { tab: 'school', label: 'Profil & Kop', icon: uiIcon('institution', 14) },
    { tab: 'settings', label: 'Gudang API', icon: uiIcon('key', 14) },
    { tab: 'access', label: 'Akses & Drive', icon: uiIcon('shield', 14) },
    { tab: 'about', label: 'About / Panduan', icon: uiIcon('bookOpen', 14) },
    { tab: '__menu__', label: 'Lainnya', icon: uiIcon('layoutGrid', 14) }
  ];

  container.innerHTML = `
    <div class="view-atmosphere mh-page">
      <div class="mh-shell">
        <section class="mh-hero">
          <div class="mh-hero-top">
            <div style="min-width:0;">
              <h2 class="mh-greeting">${escapeHtml(greeting)}, ${escapeHtml(displayName)}</h2>
              <div class="mh-school">${escapeHtml(school?.schoolName || 'SMP & SMK IT Al-Hawari')}</div>
            </div>
            <span class="mh-status-pill">${st.driveStatus?.configured ? 'Drive Aktif' : 'Cloud Aktif'}</span>
          </div>

          <div class="mh-search-row">
            <div class="mh-search-box">
              ${uiIcon('search', 16)}
              <input type="text" id="mh-global-search" placeholder="Cari dokumen, surat, atau folder..." aria-label="Cari dokumen, surat, atau folder">
            </div>
            <button type="button" id="btn-mh-search-filter" class="mh-search-filter-btn" title="Buka Filter Gudang File" aria-label="Filter Dokumen">
              ${uiIcon('sliders', 17)}
            </button>
          </div>
          <div id="mh-search-results" class="mh-search-results hidden"></div>
        </section>

        <section class="mh-kpi-strip" aria-label="Ringkasan Dashboard Utama">
          ${kpiCards.map(k => `
            <button type="button" class="mh-kpi-card ${k.tone}" data-mh-tab="${k.tab}">
              <span class="mh-kpi-ico">${k.icon}</span>
              <span class="mh-kpi-body">
                <strong>${k.value}</strong>
                <span>${escapeHtml(k.label)}</span>
                <small>${escapeHtml(k.sub)}</small>
              </span>
            </button>
          `).join('')}
        </section>

        <section class="mh-section">
          <div class="mh-section-head">
            <h3>Navigasi Utama</h3>
            <button type="button" class="mh-see-all-btn" data-mh-tab="__menu__">
              <span>Semua Modul</span>${uiIcon('chevronRight', 14)}
            </button>
          </div>

          <div class="mh-quick-grid" aria-label="Menu Cepat Utama">
            ${quickTiles.map(tile => `
              <button type="button" class="mh-quick-tile ${tile.highlight ? 'is-highlight' : ''}" data-mh-tab="${tile.id}">
                ${tile.badge > 0 ? `<span class="mh-tile-badge">${tile.badge}</span>` : ''}
                <span class="mh-tile-icon">${tile.icon}</span>
                <span class="mh-tile-label">${escapeHtml(tile.label)}</span>
              </button>
            `).join('')}
          </div>

          <div class="mh-secondary-nav" aria-label="Pengaturan dan Lainnya">
            ${secondaryLinks.map(item => `
              <button type="button" class="mh-sec-pill" data-mh-tab="${item.tab}">
                ${item.icon}<span>${escapeHtml(item.label)}</span>
              </button>
            `).join('')}
          </div>
        </section>

        <section class="mh-section">
          <div class="mh-section-head">
            <h3>Dokumen Terbaru</h3>
            <button type="button" id="btn-mh-see-all" class="mh-see-all-btn">
              <span>Lihat Semua</span>${uiIcon('chevronRight', 14)}
            </button>
          </div>

          <div class="mh-recent-list">
            ${recentFeed.length === 0 ? `
              <div class="mh-recent-empty">Belum ada dokumen. Ketuk <strong>Buat Surat</strong> atau buka <strong>Gudang File</strong> untuk mulai mengunggah.</div>
            ` : recentFeed.map(item => `
              <button type="button" class="mh-recent-row" data-mh-recent-tab="${item.tab}">
                <span class="mh-recent-thumb ${item.thumbDataUrl ? 'has-img' : item.badgeCls}">
                  ${item.thumbDataUrl
                    ? `<img src="${escapeHtml(item.thumbDataUrl)}" alt="${escapeHtml(item.title)}">`
                    : `<span>${escapeHtml(item.badgeCode)}</span>`}
                </span>
                <span class="mh-recent-meta">
                  <strong>${escapeHtml(item.title)}</strong>
                  <small>${escapeHtml(item.subTitle)}</small>
                </span>
                <span class="mh-recent-chevron">${uiIcon('chevronRight', 16)}</span>
              </button>
            `).join('')}
          </div>
        </section>

        <section class="mh-summary-grid" aria-label="Ringkasan Penyimpanan dan Dokumen">
          <div class="mh-summary-card is-mint" data-mh-summary-tab="doc-vault" role="button" tabindex="0">
            <div class="mh-summary-head">
              <span class="mh-summary-ico">${uiIcon('cloud', 15)}</span>
              <span>Penyimpanan Drive</span>
            </div>
            <div class="mh-summary-sub">${formatStorageCapacitySize(storageCap.usedBytes)} / ${formatStorageCapacitySize(storageCap.totalCapacityBytes)} &bull; Sisa ${formatStorageCapacitySize(storageCap.freeBytes)}</div>
            <div class="mh-progress-row">
              <div class="mh-progress-track">
                <div class="mh-progress-fill" style="width:${driveBarWidthPct.toFixed(1)}%;"></div>
              </div>
              <span class="mh-progress-pct">${storageCap.usedPercentLabel}</span>
            </div>
          </div>

          <div class="mh-summary-card is-sky" data-mh-summary-tab="doc-vault" role="button" tabindex="0">
            <div class="mh-summary-head">
              <span class="mh-summary-ico">${uiIcon('docClean', 15)}</span>
              <span>Total Dokumen</span>
            </div>
            <div class="mh-summary-big"><strong>${totalItems}</strong> <span>Dokumen</span></div>
            <div class="mh-summary-trend">&uarr; ${stats.total} arsip gudang &bull; ${outgoing.length} surat</div>
          </div>
        </section>
      </div>
    </div>
  `;

  const goTab = (tab) => {
    if (tab === '__menu__') {
      onOpenMenuSheet?.();
      return;
    }
    if (tab === '__kasus__') {
      onEnterKasus?.();
      return;
    }
    onNavigateTab?.(tab);
  };

  container.querySelectorAll('[data-mh-tab]').forEach(btn => {
    btn.addEventListener('click', () => goTab(btn.dataset.mhTab));
  });
  container.querySelectorAll('[data-mh-recent-tab]').forEach(btn => {
    btn.addEventListener('click', () => goTab(btn.dataset.mhRecentTab));
  });
  container.querySelectorAll('[data-mh-summary-tab]').forEach(card => {
    card.addEventListener('click', () => goTab(card.dataset.mhSummaryTab));
  });
  container.querySelector('#btn-mh-see-all')?.addEventListener('click', () => goTab('doc-vault'));
  container.querySelector('#btn-mh-search-filter')?.addEventListener('click', () => goTab('doc-vault'));

  const searchInp = container.querySelector('#mh-global-search');
  const resultsEl = container.querySelector('#mh-search-results');
  searchInp?.addEventListener('input', () => {
    if (!resultsEl) return;
    const q = searchInp.value;
    if (!q.trim()) {
      resultsEl.classList.add('hidden');
      resultsEl.innerHTML = '';
      return;
    }
    const matches = searchAllWorkspaceItems(q, { generalDocs, outgoing, incoming, vault });
    resultsEl.classList.remove('hidden');
    if (matches.length === 0) {
      resultsEl.innerHTML = `<div class="mh-search-empty">Tidak ada dokumen atau surat yang cocok untuk "${escapeHtml(q)}".</div>`;
      return;
    }
    resultsEl.innerHTML = matches.map(m => `
      <button type="button" class="mh-search-hit" data-hit-tab="${m.tab}">
        <span class="doc-vault-file-icon ${escapeHtml(m.badgeCls)}">${escapeHtml(m.badgeCode)}</span>
        <span class="mh-search-hit-body">
          <strong>${escapeHtml(m.title)}</strong>
          <small>${escapeHtml(m.sub)}</small>
        </span>
      </button>
    `).join('');
    resultsEl.querySelectorAll('[data-hit-tab]').forEach(hit => {
      hit.addEventListener('click', () => goTab(hit.dataset.hitTab));
    });
  });
}
