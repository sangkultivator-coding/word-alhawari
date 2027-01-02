/**
 * js/ui/appHubView.js - Beranda Utama / App Hub Multi-Aplikasi AI DocBuilder
 * Desain institusional modern: Header bersih dengan emblem resmi sekolah & pencarian global,
 * Hero wave navy-teal dengan 5 kartu aplikasi (CertiPro spotlight navy-emas),
 * grid pintasan administrasi 6-kolom, dan 3 widget ringkasan harian.
 */

import { store } from '../state.js';
import { uiIcon } from './icons.js';
import { getPendingAccLetters, getRoleLabel, isCanvasLockedForUser, isWalasUser } from '../auth/permissions.js';
import { computeCorrespondenceAnalytics } from '../letters/analytics.js';
import { scoreSmartRecord } from '../utils/smartSearch.js';
import { formatGeneralDocSize } from '../letters/generalDocs.js';
import { showToast } from './notification.js';

export const HUB_START_PAGE_PREF_KEY = 'ai_docbuilder_start_page_v1';

export function getPreferredStartPage() {
  try {
    if (typeof localStorage !== 'undefined') {
      const saved = localStorage.getItem(HUB_START_PAGE_PREF_KEY);
      if (saved === 'word' || saved === 'hub') return saved;
    }
  } catch {}
  return 'hub';
}

export function setPreferredStartPage(mode = 'hub') {
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(HUB_START_PAGE_PREF_KEY, mode === 'word' ? 'word' : 'hub');
    }
  } catch {}
}

function escapeHtml(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getGreetingByHour(date = new Date()) {
  const h = date.getHours();
  if (h < 11) return 'Selamat pagi';
  if (h < 15) return 'Selamat siang';
  if (h < 19) return 'Selamat sore';
  return 'Selamat malam';
}

function formatCompactDate(val = '') {
  const s = String(val || '').trim();
  if (!s) return 'Baru saja';
  const d = new Date(s.length === 10 ? `${s}T00:00:00` : s);
  if (Number.isNaN(d.getTime())) return s;
  const now = new Date();
  if (d.toDateString() === now.toDateString()) {
    return `Hari ini, ${d.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }).replace(':', '.')}`;
  }
  const yest = new Date(now);
  yest.setDate(now.getDate() - 1);
  if (d.toDateString() === yest.toDateString()) {
    return 'Kemarin';
  }
  return d.toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' });
}

function collectRecentItems(state) {
  const feed = [];
  for (const out of state.outgoingLetters || []) {
    if (!out) continue;
    feed.push({
      id: out.id,
      targetTab: 'outgoing',
      category: 'Surat Keluar',
      title: out.title || out.nomorSurat || 'Surat Keluar',
      meta: `${out.nomorSurat || 'Surat Resmi'} · ${formatCompactDate(out.recordedAt || out.createdAt || out.tanggalSurat)}`,
      ts: new Date(out.recordedAt || out.createdAt || out.tanggalSurat || 0).getTime() || 0,
      icon: 'docClean'
    });
  }
  for (const tpl of state.letterVault || []) {
    if (!tpl) continue;
    feed.push({
      id: tpl.id,
      targetTab: 'vault',
      category: 'Gudang Surat',
      title: tpl.title || 'Template Surat',
      meta: `${tpl.category || 'Template'} · ${formatCompactDate(tpl.updatedAt || tpl.createdAt)}`,
      ts: new Date(tpl.updatedAt || tpl.createdAt || 0).getTime() || 0,
      icon: 'layers'
    });
  }
  for (const doc of state.generalDocuments || []) {
    if (!doc) continue;
    feed.push({
      id: doc.id,
      targetTab: 'doc-vault',
      category: 'Gudang File',
      title: doc.judul || doc.fileName || 'Berkas Arsip',
      meta: `${formatGeneralDocSize(doc.fileSizeBytes)} · ${formatCompactDate(doc.uploadedAt || doc.createdAt)}`,
      ts: new Date(doc.uploadedAt || doc.createdAt || 0).getTime() || 0,
      icon: 'folder'
    });
  }
  feed.sort((a, b) => b.ts - a.ts);
  return feed.slice(0, 4);
}

function searchWorkspace(query, state) {
  const q = String(query || '').trim();
  if (!q) return [];
  const hits = [];

  for (const o of state.outgoingLetters || []) {
    const score = scoreSmartRecord(o, q, item => [
      { value: item.title || '', weight: 4.5, isPrimary: true },
      { value: item.recipientName || '', weight: 4.0, isPrimary: true },
      { value: item.perihal || '', weight: 2.8, isPrimary: true },
      { value: item.nomorSurat || '', weight: 3.0 },
      { value: item.typeCode || '', weight: 1.8 }
    ]);
    if (score > 0) {
      hits.push({
        score,
        action: 'tab',
        target: 'outgoing',
        title: o.title || o.nomorSurat || 'Surat Keluar',
        sub: `Surat Keluar · ${o.nomorSurat || '-'}`,
        icon: 'sendOut'
      });
    }
  }

  for (const inc of state.incomingLetters || []) {
    const score = scoreSmartRecord(inc, q, item => [
      { value: item.namaSurat || '', weight: 4.5, isPrimary: true },
      { value: item.pengirim || '', weight: 3.2, isPrimary: true },
      { value: item.kodeSurat || '', weight: 3.0 },
      { value: item.nomorSuratAsli || '', weight: 2.4 }
    ]);
    if (score > 0) {
      hits.push({
        score,
        action: 'tab',
        target: 'incoming',
        title: inc.namaSurat || inc.kodeSurat || 'Surat Masuk',
        sub: `Surat Masuk · ${inc.pengirim || '-'}`,
        icon: 'inbox'
      });
    }
  }

  for (const tpl of state.letterVault || []) {
    const score = scoreSmartRecord(tpl, q, item => [
      { value: item.title || '', weight: 4.5, isPrimary: true },
      { value: item.category || '', weight: 2.5 },
      { value: item.perihal || '', weight: 2.2 }
    ]);
    if (score > 0) {
      hits.push({
        score,
        action: 'tab',
        target: 'vault',
        title: tpl.title || 'Template Surat',
        sub: `Gudang Surat · ${tpl.category || 'Draf'}`,
        icon: 'layers'
      });
    }
  }

  for (const doc of state.generalDocuments || []) {
    const score = scoreSmartRecord(doc, q, item => [
      { value: item.judul || '', weight: 4.5, isPrimary: true },
      { value: item.fileName || '', weight: 3.5, isPrimary: true },
      { value: item.folder || '', weight: 2.4 }
    ]);
    if (score > 0) {
      hits.push({
        score,
        action: 'tab',
        target: 'doc-vault',
        title: doc.judul || doc.fileName || 'Berkas',
        sub: `Gudang File · ${formatGeneralDocSize(doc.fileSizeBytes)}`,
        icon: 'folder'
      });
    }
  }

  for (const c of state.studentCases || []) {
    const score = scoreSmartRecord(c, q, item => [
      { value: item.studentName || '', weight: 4.5, isPrimary: true },
      { value: item.className || '', weight: 2.5 },
      { value: item.title || '', weight: 3.0 }
    ]);
    if (score > 0) {
      hits.push({
        score,
        action: 'kasus',
        target: 'kasus',
        title: `${c.studentName || 'Siswa'} — ${c.title || 'Catatan Kasus'}`,
        sub: `Kasus Siswa · ${c.className || '-'}`,
        icon: 'userCheck'
      });
    }
  }

  hits.sort((a, b) => b.score - a.score);
  return hits.slice(0, 7);
}

const SVG_LAUNCHER_DOTS = '<svg width="18" height="18" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><circle cx="5" cy="5" r="1.9"/><circle cx="12" cy="5" r="1.9"/><circle cx="19" cy="5" r="1.9"/><circle cx="5" cy="12" r="1.9"/><circle cx="12" cy="12" r="1.9"/><circle cx="19" cy="12" r="1.9"/><circle cx="5" cy="19" r="1.9"/><circle cx="12" cy="19" r="1.9"/><circle cx="19" cy="19" r="1.9"/></svg>';
const SVG_WORD_TILE = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M5 4h11l4 4v12a1.5 1.5 0 0 1-1.5 1.5h-13A1.5 1.5 0 0 1 4 20V5.5A1.5 1.5 0 0 1 5.5 4z" fill="currentColor" fill-opacity="0.2"/><path d="M6.8 9.2h2.1l1.1 5.2 1.4-5.2h1.3l1.4 5.2 1.1-5.2h2l-2.1 7.8h-1.8l-1.3-4.9-1.3 4.9H8.9L6.8 9.2z" fill="currentColor"/></svg>';
const SVG_MAIL_TILE = '<svg width="23" height="23" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2.5"/><path d="m3.5 7 8.5 6 8.5-6"/></svg>';
const SVG_CERT_TILE = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="4" y="4" width="16" height="12" rx="2"/><circle cx="12" cy="10" r="2.5"/><path d="m10 16-.8 4.5 2.8-1.6 2.8 1.6L14 16"/></svg>';
const SVG_BANNER_TILE = '<svg width="23" height="23" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="2.5" y="5" width="19" height="11" rx="2"/><line x1="6.5" y1="9" x2="13" y2="9"/><line x1="6.5" y1="12.5" x2="11" y2="12.5"/><circle cx="17" cy="10.5" r="1.8"/><path d="M7.5 19v-3M16.5 19v-3M5 19h5M14 19h5"/></svg>';
const SVG_CASES_TILE = '<svg width="23" height="23" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="9" cy="8.5" r="3.2"/><path d="M3.5 19c0-3 2.5-5 5.5-5s5.5 2 5.5 5"/><circle cx="16.8" cy="9.5" r="2.4"/><path d="M16.2 14.3c2.4.2 4.3 2 4.3 4.7"/></svg>';
const SVG_CHECK_CIRCLE_FILL = '<svg width="15" height="15" viewBox="0 0 24 24" fill="#16A34A" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="m8.2 12.2 2.6 2.6 5.2-5.4" fill="none" stroke="#FFFFFF" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"/></svg>';
const SVG_SHIELD_GREEN_BADGE = '<svg width="22" height="22" viewBox="0 0 24 24" fill="#DCFCE7" stroke="#16A34A" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></svg>';
const SVG_SHIELD_ACC_LG = '<svg width="40" height="40" viewBox="0 0 24 24" fill="#E8F8EE" stroke="#15803D" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></svg>';
const SVG_VERIFIED_BLUE = '<svg width="15" height="15" viewBox="0 0 24 24" fill="#2563EB" aria-hidden="true"><path d="M12 2l2.4 2.1 3.1-.4 1 3 2.7 1.6-.9 3 1 3-2.7 1.6-1 3-3.1-.4L12 22l-2.4-2.1-3.1.4-1-3-2.7-1.6.9-3-1-3 2.7-1.6 1-3 3.1.4L12 2z"/><path d="m8.8 12.2 2.2 2.2 4.4-4.6" fill="none" stroke="#FFFFFF" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/></svg>';

export function renderAppHubView(container, {
  onNavigateTab = () => {},
  onEnterCertificates = () => {},
  onEnterStudentCases = () => {},
  onLogout = null
} = {}) {
  if (!container) return;
  const state = store.getState();
  const user = state.authUser;
  const isWalas = isWalasUser(user);
  const canvasLocked = isCanvasLockedForUser(user);
  const displayName = user?.displayName || user?.username || 'Administrator';
  const roleLabel = user ? getRoleLabel(user.role) : 'Administrator';
  const startPagePref = getPreferredStartPage();

  const outgoingCount = (state.outgoingLetters || []).length;
  const incomingCount = (state.incomingLetters || []).length;
  const vaultCount = (state.letterVault || []).length;
  const fileCount = (state.generalDocuments || []).length;
  const caseCount = (state.studentCases || []).length;
  const pendingList = getPendingAccLetters(state.outgoingLetters || []);
  const pendingCount = pendingList.length;

  const syncLabel = (state.cloudSyncState === 'syncing' || state.privateSyncState === 'saving')
    ? 'Sync'
    : state.cloudSyncState === 'error'
    ? 'Offline'
    : state.driveStatus?.configured
    ? 'Drive'
    : 'Cloud';

  const analytics = computeCorrespondenceAnalytics({
    outgoingLetters: state.outgoingLetters || [],
    incomingLetters: state.incomingLetters || [],
    vaultTemplates: state.letterVault || [],
    generalDocs: state.generalDocuments || [],
    month: 'all',
    year: 'all',
    unitFilter: 'all'
  });

  const recentItems = collectRecentItems(state);

  const primaryApps = [
    {
      id: 'word-pro',
      title: 'Word Pro',
      subtitle: 'Editor surat dinas & dokumen resmi, Kop multi-unit, AI Copilot, dan QR verifikasi.',
      iconHtml: SVG_WORD_TILE,
      tone: 'is-word',
      pills: [{ text: canvasLocked ? 'Terkunci di HP' : 'Siap digunakan', cls: 'is-soft' }],
      allowed: true,
      action: 'tab',
      target: 'smart-canvas'
    },
    {
      id: 'mail-merge',
      title: 'Mail Merge',
      subtitle: 'Pembuatan surat massal otomatis dari Excel atau daftar siswa dengan ekspor PDF & ZIP.',
      iconHtml: SVG_MAIL_TILE,
      tone: 'is-mail',
      pills: [{ text: 'Otomasi massal', cls: 'is-soft' }],
      allowed: !isWalas,
      action: 'tab',
      target: 'mail-merge'
    },
    {
      id: 'certipro',
      title: 'CertiPro',
      subtitle: 'Studio pembuatan sertifikat profesional, 1.801 template, Mode AI, dan cap QR legal.',
      iconHtml: SVG_CERT_TILE,
      tone: 'is-cert-spotlight',
      isSpotlight: true,
      pills: [
        { text: 'Halaman penuh', cls: 'is-gold' },
        { text: 'Cap QR Legal', cls: 'is-cream', withCheck: true }
      ],
      allowed: !isWalas,
      action: 'sertifikat',
      target: 'sertifikat'
    },
    {
      id: 'banner-studio',
      title: 'Banner & Spanduk',
      subtitle: 'Desain spanduk, x-banner, baliho, dan poster ukuran cetak asli ala Canva/Corel.',
      iconHtml: SVG_BANNER_TILE,
      tone: 'is-banner',
      pills: [{ text: 'Segera hadir', cls: 'is-soft' }],
      isSoon: true,
      allowed: !isWalas,
      action: 'banner-soon',
      target: 'banner'
    },
    {
      id: 'kasus-siswa',
      title: 'Kasus Siswa',
      subtitle: 'Pencatatan kronologi pembinaan wali kelas dan pembuatan surat tindak lanjut resmi.',
      iconHtml: SVG_CASES_TILE,
      tone: 'is-cases',
      pills: [{ text: `${caseCount} catatan`, cls: 'is-warm' }],
      allowed: true,
      action: 'kasus',
      target: 'kasus'
    }
  ].filter(app => app.allowed);

  const adminShortcuts = [
    { tab: 'incoming', label: 'Surat Masuk', icon: 'inbox', tone: 'blue', count: incomingCount, countCls: 'is-neutral' },
    { tab: 'outgoing', label: 'Surat Keluar', icon: 'sendOut', tone: 'indigo', count: outgoingCount, countCls: 'is-blue' },
    { tab: 'vault', label: 'Gudang Surat', icon: 'folder', tone: 'amber', count: vaultCount, countCls: 'is-amber-soft' },
    { tab: 'doc-vault', label: 'Gudang File', icon: 'folderOpen', tone: 'cyan', count: fileCount, countCls: 'is-cyan' },
    { tab: 'acc-queue', label: 'Antrean ACC', icon: 'checkSquare', tone: 'emerald', count: pendingCount, countCls: pendingCount > 0 ? 'is-amber-solid' : 'is-neutral', highlight: pendingCount > 0 },
    { tab: 'analytics', label: 'Statistik', icon: 'barChart', tone: 'purple', count: null },
    { tab: 'ai-chat', label: 'AI Asisten', icon: 'sparkle', tone: 'violet', count: null },
    { tab: 'settings-hub', label: 'Pengaturan', icon: 'settings', tone: 'slate', count: null },
    { tab: 'about', label: 'Panduan', icon: 'bookOpen', tone: 'indigo', count: null }
  ].filter(item => !isWalas || item.tab === 'about');

  container.innerHTML = `
    <div class="hub2-shell" id="hub-workspace">
      <!-- TOP BAR INSTITUSIONAL BERSIH -->
      <header class="hub2-topbar">
        <div class="hub2-topbar-inner">
          <div class="hub2-brand-area">
            <button type="button" class="hub2-dots-btn" id="hub2-btn-home" title="Beranda AI DocBuilder" aria-label="Beranda">
              ${SVG_LAUNCHER_DOTS}
            </button>
            <div class="hub2-brand">
              <img src="img/AI_DocBuilder_Mobile_UI_Assets/branding/brand_logo_original.png" alt="Logo AI DocBuilder" class="hub2-brand-logo">
              <div class="hub2-brand-text">
                <strong>AI DocBuilder</strong>
                <small>AI Document Editor</small>
              </div>
            </div>
            <div class="hub2-verified-mini" title="Sistem persuratan dilengkapi QR Verifikasi & sinkronisasi Cloud">
              ${SVG_SHIELD_GREEN_BADGE}
              <div>
                <strong>Terverifikasi</strong>
                <small>QR Digital Aktif</small>
              </div>
            </div>
          </div>

          <div class="hub2-center-area">
            <div class="hub2-unit-tag">
              ${uiIcon('institution', 15)}
              <span>SMP &amp; SMK IT Al-Hawari</span>
            </div>

            <div class="hub2-gold-seal" title="Portal Resmi Yayasan & Sekolah IT Al-Hawari">
              <img src="img/logo.png" alt="Logo Sekolah" class="hub2-seal-logo">
              <div class="hub2-seal-text">
                <span>PORTAL RESMI</span>
                <strong>AL-HAWARI</strong>
                <small>YAYASAN</small>
              </div>
            </div>

            <div class="hub2-user-wrap">
              <button type="button" class="hub2-user-btn" id="hub2-user-btn" aria-haspopup="menu" aria-expanded="false">
                ${uiIcon('user', 15)}
                <span class="hub2-user-name">${escapeHtml(roleLabel)}</span>
                <span class="hub2-user-sync">${escapeHtml(syncLabel)}</span>
                ${SVG_VERIFIED_BLUE}
              </button>
              <div class="hub2-user-menu hidden" id="hub2-user-menu" role="menu">
                <div class="hub2-user-menu-head">
                  <strong>${escapeHtml(displayName)}</strong>
                  <small>${escapeHtml(roleLabel)} (${escapeHtml(user?.username || 'admin')})</small>
                </div>
                <button type="button" data-hub-tab="settings-hub" role="menuitem">${uiIcon('settings', 14)}<span>Pengaturan</span></button>
                <button type="button" data-hub-tab="about" role="menuitem">${uiIcon('bookOpen', 14)}<span>Panduan &amp; Bantuan</span></button>
                <div class="hub2-menu-sep"></div>
                <button type="button" id="hub2-btn-logout" class="is-danger" role="menuitem">${uiIcon('logOut', 14)}<span>Keluar Akun</span></button>
              </div>
            </div>
          </div>

          <div class="hub2-right-area">
            <div class="hub2-search-wrap" id="hub-search-wrap">
              <span class="hub2-search-icon" aria-hidden="true">${uiIcon('search', 15)}</span>
              <input type="search" id="hub-global-search" class="hub2-search-input"
                placeholder="Cari surat, arsip, template, atau nama siswa..."
                autocomplete="off" aria-label="Pencarian cepat lintas modul">
              <div id="hub-search-results" class="hub-search-results hidden" role="listbox"></div>
            </div>
            <button type="button" class="hub2-icon-btn" id="hub2-btn-notif" data-hub-tab="acc-queue" title="Notifikasi Antrean ACC" aria-label="Antrean ACC">
              ${uiIcon('bell', 18)}
              ${pendingCount > 0 ? `<span class="hub2-notif-badge">${pendingCount}</span>` : ''}
            </button>
            <button type="button" class="hub2-icon-btn" id="hub2-btn-settings" data-hub-tab="settings-hub" title="Pengaturan (Profil &amp; Kop, Gudang API, Akses &amp; Drive)" aria-label="Pengaturan">
              ${uiIcon('settings', 18)}
            </button>
          </div>
        </div>
      </header>

      <!-- HERO GELOMBANG NAVY–TEAL + 5 KARTU APLIKASI -->
      <section class="hub2-hero-band">
        <svg class="hub2-hero-waves" viewBox="0 0 1440 320" preserveAspectRatio="none" aria-hidden="true">
          <defs>
            <linearGradient id="hubWaveStroke" x1="0%" y1="0%" x2="100%" y2="0%">
              <stop offset="0%" stop-color="rgba(147,197,253,0.06)"/>
              <stop offset="50%" stop-color="rgba(165,243,252,0.18)"/>
              <stop offset="100%" stop-color="rgba(255,255,255,0.08)"/>
            </linearGradient>
          </defs>
          <path d="M-40,180 C240,60 440,260 760,150 C1080,40 1240,140 1480,70" fill="none" stroke="url(#hubWaveStroke)" stroke-width="1.4"/>
          <path d="M-40,205 C260,85 470,275 790,170 C1100,65 1260,165 1480,95" fill="none" stroke="url(#hubWaveStroke)" stroke-width="1.1"/>
          <path d="M-40,230 C280,115 500,295 820,192 C1120,90 1280,190 1480,120" fill="none" stroke="url(#hubWaveStroke)" stroke-width="0.9"/>
          <path d="M-40,255 C300,145 530,310 850,215 C1140,118 1300,215 1480,145" fill="none" stroke="url(#hubWaveStroke)" stroke-width="0.8"/>
          <path d="M0,320 C360,265 680,310 1040,248 C1260,210 1380,232 1440,220 L1440,320 Z" fill="rgba(255,255,255,0.08)"/>
        </svg>

        <div class="hub2-hero-inner">
          <div class="hub2-hero-top">
            <div class="hub2-greeting">
              <div class="hub2-greeting-row">
                <h1>${escapeHtml(getGreetingByHour())}, ${escapeHtml(displayName)}</h1>
                <span class="hub2-account-pill">${uiIcon('check', 12)}<span>Akun Aktif</span></span>
              </div>
              <p>SMP &amp; SMK IT Al-Hawari · Pilih aplikasi untuk mulai bekerja atau melanjutkan dokumen terakhir.</p>
            </div>
            <div class="hub2-security-pill">
              ${uiIcon('shieldCheck', 15)}
              <span>Keamanan Sistem · Tanda Tangan Elektronik &amp; QR Verifikasi</span>
            </div>
          </div>

          <div class="hub2-apps-section-head">
            <h2>Aplikasi Utama</h2>
            <span>${primaryApps.length} modul terintegrasi</span>
          </div>

          <div class="hub2-apps-grid">
            ${primaryApps.map(app => `
              <button type="button" class="hub2-app-card ${app.tone} ${app.isSpotlight ? 'is-spotlight' : ''} ${app.isSoon ? 'is-soon' : ''}"
                data-hub-action="${app.action}" data-hub-target="${app.target}">
                <div class="hub2-app-card-top">
                  <span class="hub2-app-icon">${app.iconHtml}</span>
                  <div class="hub2-app-pills">
                    ${app.pills.map(p => `
                      <span class="hub2-pill ${p.cls}">${p.withCheck ? uiIcon('checkCircle', 11) : ''}<span>${escapeHtml(p.text)}</span></span>
                    `).join('')}
                  </div>
                </div>
                <div class="hub2-app-body">
                  <strong>${escapeHtml(app.title)}</strong>
                  <p>${escapeHtml(app.subtitle)}</p>
                </div>
                <div class="hub2-app-foot">
                  <span>${app.isSoon ? 'Lihat rencana' : 'Buka aplikasi'}</span>
                  ${uiIcon('chevronRight', 15)}
                </div>
              </button>
            `).join('')}
          </div>
        </div>
      </section>

      <!-- KONTEN BAWAH: PINTASAN + 3 WIDGET -->
      <main class="hub2-content">
        <div class="hub2-content-inner">
          ${adminShortcuts.length > 0 ? `
            <section class="hub2-section" aria-label="Administrasi, Arsip dan Pengaturan">
              <h2 class="hub2-section-title">Administrasi, Arsip &amp; Pengaturan</h2>
              <div class="hub2-shortcuts-grid">
                ${adminShortcuts.map(sc => `
                  <button type="button" class="hub2-shortcut-tile ${sc.highlight ? 'is-alert' : ''}" data-hub-tab="${sc.tab}">
                    <span class="hub2-sc-icon tone-${sc.tone}">${uiIcon(sc.icon, 16)}</span>
                    <span class="hub2-sc-label">${escapeHtml(sc.label)}</span>
                    ${sc.count !== null ? `<span class="hub2-sc-count ${sc.countCls}">${sc.count}</span>` : ''}
                  </button>
                `).join('')}
              </div>
            </section>
          ` : ''}

          ${!isWalas ? `
            <section class="hub2-widgets-grid" aria-label="Ringkasan Hari Ini">
              <article class="hub2-widget-card">
                <div class="hub2-widget-head">
                  <h3>Statistik Persuratan</h3>
                  <button type="button" class="hub2-widget-link" data-hub-tab="analytics">Detail &rarr;</button>
                </div>
                <div class="hub2-stat-row">
                  <div class="hub2-stat-cell">
                    <span>Surat Keluar</span>
                    <div class="hub2-stat-val">
                      <strong>${analytics.kpi.totalOutgoing}</strong>
                      ${analytics.kpi.totalOutgoing > 0 ? SVG_CHECK_CIRCLE_FILL : ''}
                    </div>
                  </div>
                  <div class="hub2-stat-cell">
                    <span>Surat Masuk</span>
                    <div class="hub2-stat-val"><strong>${analytics.kpi.totalIncoming}</strong></div>
                  </div>
                  <div class="hub2-stat-cell">
                    <span>Sah QR</span>
                    <div class="hub2-stat-val">
                      <strong>${analytics.kpi.sahCount}</strong>
                      ${analytics.kpi.sahCount > 0 ? SVG_CHECK_CIRCLE_FILL : ''}
                    </div>
                  </div>
                </div>
                <div class="hub2-widget-foot">
                  <span>Rasio persetujuan ${analytics.sla.approveRatePct}% · ${analytics.kpi.totalVaultTemplates} template tersimpan</span>
                  <span class="hub2-foot-ok">${uiIcon('checkCircle', 13)} Sistem QR Verifikasi</span>
                </div>
              </article>

              <article class="hub2-widget-card">
                <div class="hub2-widget-head">
                  <h3>Antrean Pengesahan (ACC)</h3>
                  <button type="button" class="hub2-widget-link" data-hub-tab="acc-queue">Buka antrean &rarr;</button>
                </div>
                ${pendingCount === 0 ? `
                  <div class="hub2-acc-ok-state">
                    <div class="hub2-acc-shield">${SVG_SHIELD_ACC_LG}</div>
                    <strong>Semua pengajuan tertangani</strong>
                    <small>Tidak ada surat menunggu tanda tangan saat ini.</small>
                    <span class="hub2-foot-ok">${uiIcon('checkCircle', 13)} Tanda Tangan Elektronik Sah</span>
                  </div>
                ` : `
                  <div class="hub2-widget-list">
                    ${pendingList.slice(0, 2).map(item => `
                      <button type="button" class="hub2-widget-row" data-hub-tab="acc-queue">
                        <span class="hub2-doc-mini is-amber">${uiIcon('clock', 15)}</span>
                        <span class="hub2-row-copy">
                          <strong>${escapeHtml(item.title || 'Surat Dinas')}</strong>
                          <small>${escapeHtml(item.nomorSurat || '-')} · ${escapeHtml(item.recipientName || '-')}</small>
                        </span>
                        <span class="hub-pending-pill">Pending</span>
                      </button>
                    `).join('')}
                  </div>
                `}
              </article>

              <article class="hub2-widget-card">
                <div class="hub2-widget-head">
                  <h3>Terakhir Dibuka</h3>
                  <button type="button" class="hub2-widget-link" data-hub-tab="outgoing">Semua arsip &rarr;</button>
                </div>
                ${recentItems.length === 0 ? `
                  <div class="hub2-acc-ok-state">
                    <strong>Belum ada aktivitas terbaru</strong>
                    <small>Mulai buat surat di Word Pro untuk melihat riwayat di sini.</small>
                  </div>
                ` : `
                  <div class="hub2-widget-list">
                    ${recentItems.slice(0, 3).map(it => `
                      <button type="button" class="hub2-widget-row" data-hub-tab="${it.targetTab}">
                        <span class="hub2-doc-mini">${uiIcon(it.icon, 15)}</span>
                        <span class="hub2-row-copy">
                          <strong>${escapeHtml(it.title)}</strong>
                          <small>${escapeHtml(it.category)} · ${escapeHtml(it.meta)}</small>
                        </span>
                      </button>
                    `).join('')}
                  </div>
                `}
              </article>
            </section>
          ` : ''}

          ${!isWalas ? `
            <div class="hub-pref-footer">
              <label class="hub-pref-check">
                <input type="checkbox" id="hub-chk-start-default" ${startPagePref === 'hub' ? 'checked' : ''}>
                <span>Jadikan Beranda ini sebagai halaman awal saat login</span>
              </label>
            </div>
          ` : ''}
        </div>
      </main>
    </div>
  `;

  // User dropdown toggle inside Hub topbar
  const userBtn = container.querySelector('#hub2-user-btn');
  const userMenu = container.querySelector('#hub2-user-menu');
  userBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    const isHidden = userMenu?.classList.toggle('hidden');
    userBtn.setAttribute('aria-expanded', isHidden ? 'false' : 'true');
  });
  container.querySelector('#hub2-btn-logout')?.addEventListener('click', () => {
    userMenu?.classList.add('hidden');
    if (typeof onLogout === 'function') onLogout();
    else document.getElementById('header-btn-logout')?.click();
  });

  // Bind primary app card actions
  container.querySelectorAll('[data-hub-action]').forEach(btn => {
    btn.addEventListener('click', () => {
      const action = btn.dataset.hubAction;
      const target = btn.dataset.hubTarget;
      if (action === 'tab' && target) {
        onNavigateTab(target);
      } else if (action === 'sertifikat') {
        onEnterCertificates();
      } else if (action === 'kasus') {
        onEnterStudentCases();
      } else if (action === 'banner-soon') {
        showToast('Studio Banner & Spanduk disiapkan pada tahap berikutnya sebagai halaman kanvas tersendiri.', 'info');
      }
    });
  });

  // Bind shortcut & widget links
  container.querySelectorAll('[data-hub-tab]').forEach(btn => {
    btn.addEventListener('click', () => {
      const tab = btn.dataset.hubTab;
      userMenu?.classList.add('hidden');
      if (tab) onNavigateTab(tab);
    });
  });

  // Bind start-page preference
  container.querySelector('#hub-chk-start-default')?.addEventListener('change', (e) => {
    const useHub = Boolean(e.target.checked);
    setPreferredStartPage(useHub ? 'hub' : 'word');
    showToast(
      useHub ? 'Beranda ditetapkan sebagai halaman awal.' : 'Word Pro ditetapkan sebagai halaman awal berikutnya.',
      'success'
    );
  });

  // Bind live global search
  const searchInput = container.querySelector('#hub-global-search');
  const resultsEl = container.querySelector('#hub-search-results');
  const searchWrap = container.querySelector('#hub-search-wrap');

  const renderSearchResults = (rawQuery) => {
    if (!resultsEl) return;
    const q = String(rawQuery || '').trim();
    if (!q) {
      resultsEl.classList.add('hidden');
      resultsEl.innerHTML = '';
      return;
    }
    const hits = searchWorkspace(q, store.getState());
    if (hits.length === 0) {
      resultsEl.innerHTML = `<div class="hub-search-empty">Tidak ditemukan hasil untuk "${escapeHtml(q)}".</div>`;
      resultsEl.classList.remove('hidden');
      return;
    }
    resultsEl.innerHTML = hits.map((h, idx) => `
      <button type="button" class="hub-search-item" data-hit-idx="${idx}" role="option">
        <span class="hub-row-icon">${uiIcon(h.icon, 14)}</span>
        <span class="hub-widget-row-copy">
          <strong>${escapeHtml(h.title)}</strong>
          <small>${escapeHtml(h.sub)}</small>
        </span>
      </button>
    `).join('');
    resultsEl.classList.remove('hidden');
    resultsEl.querySelectorAll('[data-hit-idx]').forEach(btn => {
      btn.addEventListener('click', () => {
        const hit = hits[Number(btn.dataset.hitIdx)];
        if (!hit) return;
        resultsEl.classList.add('hidden');
        if (hit.action === 'kasus') onEnterStudentCases();
        else onNavigateTab(hit.target);
      });
    });
  };

  searchInput?.addEventListener('input', (e) => renderSearchResults(e.target.value));
  searchInput?.addEventListener('focus', (e) => {
    if (e.target.value.trim()) renderSearchResults(e.target.value);
  });
  searchInput?.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      resultsEl?.classList.add('hidden');
      searchInput.blur();
    }
  });
  container.querySelector('#hub-workspace')?.addEventListener('click', (e) => {
    if (searchWrap && !searchWrap.contains(e.target)) {
      resultsEl?.classList.add('hidden');
    }
    if (userMenu && !e.target.closest('.hub2-user-wrap')) {
      userMenu.classList.add('hidden');
      userBtn?.setAttribute('aria-expanded', 'false');
    }
  });
}
