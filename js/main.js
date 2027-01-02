/**
 * main.js - Bootstrap Aplikasi Word Processor & AI Copilot Persuratan Sekolah
 */

import { store } from './state.js';
import {
  renderSmartWordCanvas,
  getActiveSmartDocModel,
  triggerSmartCanvasPrintWithChoice,
  triggerSmartCanvasPrintPreview,
  triggerSmartCanvasDownloadWithChoice
} from './ui/smartWordCanvas.js';
import { renderOutgoingLettersView } from './ui/outgoingLettersView.js';
import { renderIncomingLettersView } from './ui/incomingLettersView.js';
import { renderGeneralDocsView } from './ui/generalDocsView.js';
import { renderVaultView } from './ui/vaultView.js';
import { renderSettingsHubView } from './ui/settingsHubView.js';
import { initCursorHoverEffect } from './ui/cursorHoverEffect.js';
import { renderAccApprovalView } from './ui/accApprovalView.js';
import { renderAiChatWorkspace } from './ui/aiChatWorkspace.js';
import { renderMailMergeView } from './ui/mailMergeView.js';
import { renderCertificatesPortal } from './ui/certificatesView.js';
import { renderMobileHomeView } from './ui/mobileHomeView.js';
import { renderAppHubView, getPreferredStartPage } from './ui/appHubView.js';
import { renderAboutView } from './ui/aboutView.js';
import { renderAnalyticsView } from './ui/analyticsView.js';
import { renderStudentCasesPortal } from './ui/studentCasesView.js';
import {
  renderLiveAccTray,
  recordCompletedAccForTray,
  resetAccTrayNotifications
} from './ui/accQueueWidget.js';
import { initLiveSync, startLiveSync, stopLiveSync, forcePollNow } from './sync/liveSync.js';
import { renderLoginView, hideLoginView } from './ui/loginView.js';
import { renderQrVerificationView } from './ui/verifyView.js';
import { renderDocx } from './docx/render.js';
import { downloadFile } from './utils/download.js';
import { showToast } from './ui/notification.js';
import { runSafeWindowPrint, syncGlobalPrintPageStyle } from './ui/printChoiceModal.js';
import {
  canSwitchUnits,
  getPendingAccLetters,
  getRoleLabel,
  getUnitDisplayName,
  isCanvasLockedForUser,
  isWalasUser
} from './auth/permissions.js';
import {
  clearActiveWorkspaceUnitId,
  clearStoredAuthToken,
  fetchWorkspaceBootstrap,
  getActiveWorkspaceUnitId,
  getStoredAuthToken,
  onWorkspaceUnauthorized,
  saveStudentCaseCloud,
  setActiveWorkspaceUnitId
} from './sync/workspaceClient.js';
import { initPwa } from './pwa.js';
import { uiIcon } from './ui/icons.js';
import { toggleAppFullscreen } from './ui/workspaceShellHelper.js';

const CACHED_USER_KEY = 'ai_docbuilder_cached_user';

function saveCachedUserSummary(user) {
  if (typeof localStorage === 'undefined') return;
  try {
    if (user) {
      localStorage.setItem(CACHED_USER_KEY, JSON.stringify({
        id: user.id,
        username: user.username,
        displayName: user.displayName,
        role: user.role,
        unitId: user.unitId || 'smk',
        defaultUnit: user.defaultUnit || 'smk',
        active: user.active !== false
      }));
    } else {
      localStorage.removeItem(CACHED_USER_KEY);
    }
  } catch {}
}

function getCachedUserSummary() {
  if (typeof localStorage === 'undefined') return null;
  try {
    const raw = localStorage.getItem(CACHED_USER_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch {
    return null;
  }
}

document.addEventListener('DOMContentLoaded', () => {
  initCursorHoverEffect();
  initApp();
});

async function initApp() {
  const mainContainer = document.getElementById('main-content-view');
  const params = new URLSearchParams(window.location.search);
  const verifyParam = params.get('v');

  // Rute Publik QR Verifikasi Surat (?v=<verificationId>) — langsung tampilkan portal verifikasi tanpa editor/login
  if (verifyParam !== null) {
    renderQrVerificationView(mainContainer, verifyParam);
    return;
  }

  let currentTab = 'hub';
  let activeAppMode = 'word'; // 'word' | 'kasus' | 'sertifikat'
  let lastTabBeforePortal = 'hub';
  const appRootEl = document.getElementById('app');
  const studentCasesHostEl = document.getElementById('student-cases-app');
  const certificatesHostEl = document.getElementById('certificates-app');
  const headerHubBtn = document.getElementById('header-btn-hub');
  const headerCasePortalBtn = document.getElementById('header-btn-case-portal');
  const headerCertPortalBtn = document.getElementById('header-btn-cert-portal');
  const appHeaderEl = document.getElementById('app-header');
  const brandHomeEl = document.getElementById('header-brand-home');
  const brandSubtitleEl = document.getElementById('header-brand-subtitle');
  const docTitleInputEl = document.getElementById('header-doc-title-input');
  const autosaveStatusEl = document.getElementById('header-autosave-status');
  const autosaveTextEl = document.getElementById('header-autosave-text');
  const headerSaveBtn = document.getElementById('header-btn-save');
  const headerUndoBtn = document.getElementById('header-btn-undo');
  const headerRedoBtn = document.getElementById('header-btn-redo');
  const headerPdfBtn = document.getElementById('header-btn-pdf');
  const headerSettingsBtn = document.getElementById('header-btn-settings');
  const headerFullscreenBtn = document.getElementById('header-btn-fullscreen');
  const headerNotifBtn = document.getElementById('header-btn-notif');
  const headerNotifBadgeEl = document.getElementById('header-notif-badge');
  const unitWrapEl = document.getElementById('header-unit-wrap');
  const unitBadgeEl = document.getElementById('header-unit-badge');
  const unitBadgeTextEl = document.getElementById('header-unit-badge-text');
  const unitSelectEl = document.getElementById('header-unit-select');
  const moduleNavEl = document.getElementById('app-module-nav');
  const navOverflowWrapEl = document.getElementById('nav-overflow-wrap');
  const navOverflowBtn = document.getElementById('btn-nav-overflow');
  const navOverflowMenuEl = document.getElementById('nav-overflow-menu');
  const navTabs = document.querySelectorAll('.nav-tab');
  const userPillBtn = document.getElementById('header-user-pill');
  const userMenuEl = document.getElementById('header-user-menu');
  const userMenuNameEl = document.getElementById('header-menu-user-name');
  const userMenuSubEl = document.getElementById('header-menu-user-sub');
  const userRoleBadge = document.getElementById('header-user-role-badge');
  const syncDotEl = document.getElementById('header-sync-dot');
  const logoutBtn = document.getElementById('header-btn-logout');
  const accNavBadgeEl = document.getElementById('nav-acc-badge');
  const mobileNotifBtn = document.getElementById('btn-mobile-notif');
  const mobileMenuBtn = document.getElementById('btn-mobile-menu');
  const mobileMoreTabsBtn = document.getElementById('btn-mobile-more-tabs');
  const mobileMenuBadgeEl = document.getElementById('mobile-menu-badge');
  const mobileUserChipEl = document.getElementById('mobile-user-chip');
  const mobileUserChipLabelEl = document.getElementById('mobile-user-chip-label');
  const mobileSyncDotEl = document.getElementById('mobile-sync-dot');
  const bottomNavEl = document.getElementById('mobile-bottom-nav');
  const bottomHomeLabelEl = document.getElementById('bottom-home-label');
  const bottomFabLabelEl = document.getElementById('bottom-fab-label');
  const bottomAccBadgeEl = document.getElementById('bottom-acc-badge');
  const mobileFabBtn = document.getElementById('btn-mobile-fab');
  const mobileFabSheet = document.getElementById('mobile-fab-sheet');
  const mobileNavSheet = document.getElementById('mobile-nav-sheet');
  let lastMobileLockState = isCanvasLockedForUser(store.getState().authUser);

  // Adaptive Desktop Module Navigation Overflow Controller
  function layoutDesktopModuleNav() {
    if (!moduleNavEl || !navOverflowWrapEl || !navOverflowMenuEl || !navOverflowBtn) return;
    if (window.innerWidth <= 860) {
      navTabs.forEach(t => t.classList.remove('is-overflow-hidden'));
      navOverflowWrapEl.classList.add('hidden');
      navOverflowMenuEl.classList.add('hidden');
      return;
    }

    const tabsList = [...navTabs];
    tabsList.forEach(t => t.classList.remove('is-overflow-hidden'));
    navOverflowWrapEl.classList.add('hidden');

    const navWidth = moduleNavEl.clientWidth - 24;
    if (navWidth <= 120) return;

    const totalNeeded = tabsList.reduce((sum, el) => sum + el.offsetWidth + 4, 0);
    if (totalNeeded <= navWidth) {
      navOverflowMenuEl.innerHTML = '';
      navOverflowMenuEl.classList.add('hidden');
      return;
    }

    const overflowReserve = 96;
    const maxVisibleWidth = Math.max(200, navWidth - overflowReserve);
    let used = 0;
    const overflowTabs = [];
    for (const tab of tabsList) {
      const w = tab.offsetWidth + 4;
      if (used + w <= maxVisibleWidth) {
        used += w;
      } else {
        tab.classList.add('is-overflow-hidden');
        overflowTabs.push(tab);
      }
    }

    if (overflowTabs.length === 0) {
      navOverflowWrapEl.classList.add('hidden');
      return;
    }

    navOverflowWrapEl.classList.remove('hidden');
    const hasActiveInOverflow = overflowTabs.some(t => t.classList.contains('active'));
    navOverflowBtn.classList.toggle('has-active', hasActiveInOverflow);
    navOverflowMenuEl.innerHTML = overflowTabs.map(tab => {
      const tabKey = tab.dataset.tab;
      const iconHtml = tab.querySelector('svg')?.outerHTML || '';
      const labelText = tab.querySelector('span')?.textContent?.trim() || tabKey;
      const badgeEl = tab.querySelector('.nav-acc-badge:not(.hidden)');
      const badgeHtml = badgeEl ? `<span class="nav-acc-badge">${badgeEl.textContent}</span>` : '';
      return `
        <button type="button" class="nav-overflow-item ${tab.classList.contains('active') ? 'is-active' : ''}" data-overflow-tab="${tabKey}" role="menuitem">
          <span class="nav-overflow-item-lead">${iconHtml}<span>${labelText}</span></span>
          ${badgeHtml}
        </button>
      `;
    }).join('');
    navOverflowMenuEl.querySelectorAll('[data-overflow-tab]').forEach(btn => {
      btn.onclick = () => {
        navOverflowMenuEl.classList.add('hidden');
        navOverflowBtn.setAttribute('aria-expanded', 'false');
        activateNavTab(btn.dataset.overflowTab);
      };
    });
  }

  navOverflowBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    const isHidden = navOverflowMenuEl.classList.toggle('hidden');
    navOverflowBtn.setAttribute('aria-expanded', isHidden ? 'false' : 'true');
  });

  if (typeof ResizeObserver !== 'undefined' && moduleNavEl) {
    const navRo = new ResizeObserver(() => layoutDesktopModuleNav());
    navRo.observe(moduleNavEl);
  }

  function closeHeaderMenus() {
    if (userMenuEl) userMenuEl.classList.add('hidden');
    if (userPillBtn) userPillBtn.setAttribute('aria-expanded', 'false');
    if (navOverflowMenuEl) navOverflowMenuEl.classList.add('hidden');
    if (navOverflowBtn) navOverflowBtn.setAttribute('aria-expanded', 'false');
  }

  document.addEventListener('click', (e) => {
    if (!e.target.closest('.header-user-dropdown-wrap') && !e.target.closest('#nav-overflow-wrap')) {
      closeHeaderMenus();
    }
  });

  const goHomeHub = () => {
    const curUser = store.getState().authUser;
    if (isWalasUser(curUser)) {
      activateNavTab('hub');
      return;
    }
    activateNavTab('hub');
  };

  headerHubBtn?.addEventListener('click', goHomeHub);
  brandHomeEl?.addEventListener('click', goHomeHub);

  // Sync nama dokumen aktif & status autosave di Application Header
  function syncHeaderDocTitleFromStore() {
    if (!docTitleInputEl || document.activeElement === docTitleInputEl) return;
    const st = store.getState();
    let title = '';
    if (currentTab === 'hub' || currentTab === 'mobile-home') {
      title = 'Beranda';
    } else if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      const activeEntry = store.getActiveVaultEntry('smart');
      title = activeEntry?.title || activeEntry?.name || st.activeUploadedDocx?.fileName || st.smartDocument?.meta?.title || 'Dokumen Word Pro';
    } else {
      const activeTabEl = document.querySelector(`.nav-tab[data-tab="${CSS.escape(currentTab)}"] span`);
      title = activeTabEl?.textContent?.trim() || 'AI DocBuilder';
    }
    const displayTitle = (currentTab === 'canvas' || currentTab === 'smart-canvas') && !/\.[a-z0-9]{2,5}$/i.test(title)
      ? `${title}.docx`
      : title;
    docTitleInputEl.value = displayTitle;
    docTitleInputEl.disabled = !(currentTab === 'canvas' || currentTab === 'smart-canvas');
  }

  window.addEventListener('docbuilder:header-doc-sync', (ev) => {
    const detail = ev?.detail || {};
    if (docTitleInputEl && detail.title && document.activeElement !== docTitleInputEl) {
      const normalized = /\.[a-z0-9]{2,5}$/i.test(detail.title) ? detail.title : `${detail.title}.docx`;
      docTitleInputEl.value = normalized;
    }
    if (autosaveStatusEl && autosaveTextEl && detail.saveStatus) {
      autosaveTextEl.textContent = detail.saveStatus;
      autosaveStatusEl.classList.remove('is-saved', 'is-saving', 'is-unsaved', 'is-offline');
      autosaveStatusEl.classList.add(`is-${detail.saveState || 'saved'}`);
    }
  });

  function commitHeaderDocTitleEdit() {
    if (!docTitleInputEl || docTitleInputEl.disabled) return;
    const raw = docTitleInputEl.value.trim().replace(/\.docx$/i, '').trim();
    if (!raw) {
      syncHeaderDocTitleFromStore();
      return;
    }
    const st = store.getState();
    if ((currentTab === 'smart-canvas' || currentTab === 'canvas') && st.smartDocument) {
      const nextSmart = {
        ...st.smartDocument,
        meta: { ...(st.smartDocument.meta || {}), title: raw }
      };
      store.setState({ smartDocument: nextSmart }, false);
      const activeEntry = store.getActiveVaultEntry('smart');
      if (activeEntry?.id && typeof store.updateLetterVaultEntry === 'function') {
        store.updateLetterVaultEntry(activeEntry.id, { title: raw });
      }
      showToast(`Nama dokumen diperbarui: ${raw}`, 'success');
    }
    docTitleInputEl.value = `${raw}.docx`;
  }

  docTitleInputEl?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      docTitleInputEl.blur();
    }
  });
  docTitleInputEl?.addEventListener('blur', commitHeaderDocTitleEdit);

  // Header Quick Actions: Save, Undo, Redo, PDF, Settings, Fullscreen, Notifications
  headerSaveBtn?.addEventListener('click', () => {
    if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      mainContainer.querySelector('#smart-btn-save-vault')?.click();
    } else if (currentTab === 'mail-merge') {
      const mmSaveBtn = mainContainer.querySelector('#mm-btn-save-template');
      if (mmSaveBtn) {
        mmSaveBtn.click();
      } else {
        store.flushPrivateWorkspaceNow();
        showToast('Template Mail Merge tersimpan.', 'success');
      }
    } else {
      store.flushPrivateWorkspaceNow();
      showToast('Data ruang kerja telah disimpan.', 'success');
    }
  });

  headerUndoBtn?.addEventListener('click', () => {
    if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      mainContainer.querySelector('#smart-btn-undo')?.click();
    } else {
      document.execCommand('undo');
    }
  });

  headerRedoBtn?.addEventListener('click', () => {
    if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      mainContainer.querySelector('#smart-btn-redo')?.click();
    } else {
      document.execCommand('redo');
    }
  });

  headerPdfBtn?.addEventListener('click', () => {
    if (isCanvasLockedForUser(store.getState().authUser) && (currentTab === 'canvas' || currentTab === 'smart-canvas')) {
      showToast('Kanvas editor terkunci di Handphone. Unduh PDF melalui Antrean ACC atau Surat Keluar.', 'info');
      return;
    }
    if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      mainContainer.querySelector('#smart-btn-export-pdf')?.click();
    } else if (currentTab === 'mail-merge') {
      const mmPdfBtn = mainContainer.querySelector('#mm-btn-export-pdf');
      if (mmPdfBtn) mmPdfBtn.click();
      else mainContainer.querySelector('#mm-btn-print-all')?.click();
    } else {
      document.getElementById('header-btn-print')?.click();
    }
  });

  headerSettingsBtn?.addEventListener('click', () => {
    if ((currentTab === 'smart-canvas' || currentTab === 'canvas') && mainContainer.querySelector('#smart-btn-format-modal')) {
      mainContainer.querySelector('#smart-btn-format-modal').click();
    } else {
      activateNavTab('settings-hub');
    }
  });

  headerFullscreenBtn?.addEventListener('click', async () => {
    const isFs = await toggleAppFullscreen();
    headerFullscreenBtn.classList.toggle('is-active', isFs);
  });

  document.addEventListener('fullscreenchange', () => {
    headerFullscreenBtn?.classList.toggle('is-active', Boolean(document.fullscreenElement));
  });

  headerNotifBtn?.addEventListener('click', () => {
    closeHeaderMenus();
    activateNavTab('acc-queue');
  });

  userMenuEl?.querySelectorAll('[data-hdr-nav]').forEach(btn => {
    btn.addEventListener('click', () => {
      closeHeaderMenus();
      activateNavTab(btn.dataset.hdrNav);
    });
  });

  function setMobileMenuOpen(open) {
    if (!appHeaderEl) return;
    const isOpen = Boolean(open);
    appHeaderEl.classList.toggle('is-mobile-menu-open', isOpen);
    if (mobileMenuBtn) {
      mobileMenuBtn.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
    }
    if (mobileMoreTabsBtn) {
      mobileMoreTabsBtn.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
      const span = mobileMoreTabsBtn.querySelector('span');
      if (span) span.textContent = isOpen ? 'Tutup ▴' : 'Lainnya ▾';
    }
  }

  function closeMobileFabSheet() {
    if (!mobileFabSheet) return;
    mobileFabSheet.classList.add('hidden');
    mobileFabSheet.setAttribute('aria-hidden', 'true');
    mobileFabSheet.innerHTML = '';
  }

  function closeMobileNavSheet() {
    if (!mobileNavSheet) return;
    mobileNavSheet.classList.add('hidden');
    mobileNavSheet.setAttribute('aria-hidden', 'true');
    mobileNavSheet.innerHTML = '';
    if (mobileMenuBtn) mobileMenuBtn.setAttribute('aria-expanded', 'false');
    if (mobileMoreTabsBtn) mobileMoreTabsBtn.setAttribute('aria-expanded', 'false');
  }

  function openMobileNavSheet() {
    if (!mobileNavSheet) return;
    closeMobileFabSheet();
    setMobileMenuOpen(false);
    const stNow = store.getState();
    const user = stNow.authUser;
    const pendingCount = getPendingAccLetters(stNow.outgoingLetters || []).length;
    const syncLabel = syncDotEl?.textContent || 'Cloud';
    const installBtnEl = document.getElementById('header-btn-install');
    const canInstall = installBtnEl && !installBtnEl.classList.contains('hidden');

    const moduleTiles = [
      ...[...navTabs].map(tab => {
        const key = tab.dataset.tab;
        if (isWalasUser(user) && !['hub', 'smart-canvas', 'about'].includes(key)) return '';
        if (key === 'certificates') return '';
        const iconHtml = tab.querySelector('svg')?.outerHTML || '';
        const labelText = tab.querySelector('span')?.textContent?.trim() || key;
        const isActive = currentTab === key || (currentTab === 'canvas' && key === 'smart-canvas');
        const badgeHtml = key === 'acc-queue' && pendingCount > 0
          ? `<span class="mobile-nav-tile-badge">${pendingCount}</span>`
          : '';
        return `
          <button type="button" class="mobile-nav-sheet-tile ${isActive ? 'is-active' : ''}" data-mobile-nav-tab="${key}">
            <span class="mobile-nav-tile-icon">${iconHtml}${badgeHtml}</span>
            <span class="mobile-nav-tile-label">${labelText}</span>
          </button>
        `;
      })
    ].join('');

    mobileNavSheet.innerHTML = `
      <div class="mobile-nav-sheet-card" role="dialog" aria-label="Menu Modul &amp; Akun">
        <div class="mobile-fab-sheet-handle"></div>
        <div class="mobile-nav-sheet-head">
          <div class="mobile-nav-sheet-user">
            <span class="mobile-nav-avatar">${uiIcon('user', 18)}</span>
            <div style="min-width:0;">
              <strong>${user ? (user.displayName || user.username) : 'Pengguna'}</strong>
              <small>${user ? `${getRoleLabel(user.role)} • SMP &amp; SMK IT Al-Hawari • ${syncLabel}` : ''}</small>
            </div>
          </div>
          <button type="button" id="btn-close-mobile-nav-sheet" class="btn btn-sm btn-secondary" aria-label="Tutup Menu">${uiIcon('x', 14)}</button>
        </div>
        <div class="mobile-nav-sheet-grid">
          <button type="button" class="mobile-nav-sheet-tile ${activeAppMode === 'kasus' ? 'is-active' : ''}" id="btn-mobile-sheet-kasus">
            <span class="mobile-nav-tile-icon">${uiIcon('userCheck', 15)}</span>
            <span class="mobile-nav-tile-label">Kasus Siswa</span>
          </button>
          ${moduleTiles}
        </div>
        <div class="mobile-nav-sheet-foot">
          ${canInstall ? `<button type="button" id="btn-mobile-sheet-install" class="btn btn-sm btn-secondary">${uiIcon('download', 14)}<span>Pasang App</span></button>` : ''}
          <button type="button" id="btn-mobile-sheet-logout" class="btn btn-sm mobile-nav-logout-btn">${uiIcon('logOut', 14)}<span>Keluar Akun</span></button>
        </div>
      </div>
    `;

    mobileNavSheet.classList.remove('hidden');
    mobileNavSheet.setAttribute('aria-hidden', 'false');
    if (mobileMenuBtn) mobileMenuBtn.setAttribute('aria-expanded', 'true');
    if (mobileMoreTabsBtn) mobileMoreTabsBtn.setAttribute('aria-expanded', 'true');

    mobileNavSheet.querySelector('#btn-close-mobile-nav-sheet')?.addEventListener('click', closeMobileNavSheet);
    mobileNavSheet.onclick = (e) => {
      if (e.target === mobileNavSheet) closeMobileNavSheet();
    };
    mobileNavSheet.querySelector('#btn-mobile-sheet-kasus')?.addEventListener('click', () => {
      closeMobileNavSheet();
      enterStudentCasesMode();
    });
    mobileNavSheet.querySelectorAll('[data-mobile-nav-tab]').forEach(btn => {
      btn.addEventListener('click', () => {
        const target = btn.dataset.mobileNavTab;
        closeMobileNavSheet();
        if (target) activateNavTab(target);
      });
    });
    mobileNavSheet.querySelector('#btn-mobile-sheet-install')?.addEventListener('click', () => {
      closeMobileNavSheet();
      installBtnEl?.click();
    });
    mobileNavSheet.querySelector('#btn-mobile-sheet-logout')?.addEventListener('click', () => {
      closeMobileNavSheet();
      logoutBtn?.click();
    });
  }

  function openMobileFabSheet() {
    if (!mobileFabSheet) return;
    const stNow = store.getState();
    const user = stNow.authUser;
    const pendingCount = getPendingAccLetters(stNow.outgoingLetters || []).length;
    const canvasLocked = isCanvasLockedForUser(user);

    const actions = isWalasUser(user)
      ? [
          {
            id: 'sheet-kasus',
            icon: uiIcon('userCheck', 18),
            title: 'Portal Pencatatan Kasus Siswa',
            sub: 'Catat kronologi kasus siswa & laporan bulanan Wali Kelas',
            highlight: true,
            onClick: () => enterStudentCasesMode()
          },
          {
            id: 'sheet-wordpro',
            icon: uiIcon('filePlus', 18),
            title: 'Editor Laporan & Surat (Word Pro)',
            sub: 'Edit & cetak draf laporan bulanan atau surat pembinaan',
            onClick: () => activateNavTab('smart-canvas')
          },
          {
            id: 'sheet-about',
            icon: uiIcon('bookOpen', 18),
            title: 'Panduan Penggunaan Sistem',
            sub: 'Lihat cara kerja pencatatan kasus & laporan bulanan',
            onClick: () => activateNavTab('about')
          }
        ]
      : canvasLocked || user?.role === 'kepsek'
      ? [
          {
            id: 'sheet-acc',
            icon: uiIcon('shieldCheck', 18),
            title: pendingCount > 0 ? `Tinjau Antrean ACC (${pendingCount} Surat)` : 'Buka Antrean ACC Kepala Sekolah',
            sub: 'Periksa isi surat & terbitkan Barcode QR resmi',
            highlight: pendingCount > 0,
            onClick: () => activateNavTab('acc-queue')
          },
          {
            id: 'sheet-ai-chat',
            icon: uiIcon('sparkle', 18),
            title: 'AI Asisten Percakapan Persuratan',
            sub: 'Konsultasi redaksi surat, ringkas lampiran, atau siapkan draf baru',
            onClick: () => activateNavTab('ai-chat')
          },
          {
            id: 'sheet-delegasi',
            icon: uiIcon('lock', 18),
            title: 'Setelan Delegasi Kepsek → TU',
            sub: 'Aktifkan/kunci izin tanda tangan a.n. Kepsek oleh TU',
            onClick: () => activateNavTab('access')
          },
          {
            id: 'sheet-outgoing',
            icon: uiIcon('sendOut', 18),
            title: 'Riwayat & Arsip Surat Keluar',
            sub: 'Cetak QR, unduh .docx, atau lihat arsip Google Drive',
            onClick: () => activateNavTab('outgoing')
          },
          {
            id: 'sheet-incoming',
            icon: uiIcon('inbox', 18),
            title: 'Daftar Surat Masuk (Drive)',
            sub: 'Lihat dokumen Gambar / PDF / Foto yang diarsipkan ke Drive',
            onClick: () => activateNavTab('incoming')
          },
          {
            id: 'sheet-doc-vault',
            icon: uiIcon('vault', 18),
            title: 'Gudang Dokumen Massal (Semua Format)',
            sub: 'Arsip berkas PDF, Word, Excel, PPT & semua dokumen (ZIP)',
            onClick: () => activateNavTab('doc-vault')
          },
          {
            id: 'sheet-analytics',
            icon: uiIcon('barChart', 18),
            title: 'Statistik & Laporan Otomatis',
            sub: 'Grafik tren bulanan, SLA ACC, & buat laporan rekap resmi',
            onClick: () => activateNavTab('analytics')
          },
          {
            id: 'sheet-kasus',
            icon: uiIcon('userCheck', 18),
            title: 'Portal Pencatatan Kasus Siswa',
            sub: 'Kronologi kasus siswa, pembinaan, & surat ketentuan Kepsek',
            onClick: () => enterStudentCasesMode()
          },
          {
            id: 'sheet-school',
            icon: uiIcon('institution', 18),
            title: 'Profil Sekolah & Galeri Kop',
            sub: 'Lihat identitas sekolah dan format kop surat resmi',
            onClick: () => activateNavTab('school')
          }
        ]
      : [
          {
            id: 'sheet-ai-chat',
            icon: uiIcon('sparkle', 18),
            title: 'AI Asisten Chat Persuratan',
            sub: 'Tanya AI, buat surat baru, & revisi dokumen lewat obrolan cerdas',
            highlight: true,
            onClick: () => activateNavTab('ai-chat')
          },
          {
            id: 'sheet-wordpro',
            icon: uiIcon('filePlus', 18),
            title: 'Buat / Edit Surat (Word Pro)',
            sub: 'Editor surat resmi terpadu multi-halaman dengan kop, penomoran & AI Copilot',
            onClick: () => activateNavTab('smart-canvas')
          },
          {
            id: 'sheet-mail-merge',
            icon: uiIcon('spreadsheet', 18),
            title: 'Mail Merge & Surat Massal Excel',
            sub: 'Buat banyak surat personal sekaligus dengan tabel dinamis',
            onClick: () => activateNavTab('mail-merge')
          },
          {
            id: 'sheet-certificates',
            icon: uiIcon('award', 18),
            title: 'Generator Sertifikat & Piagam (Massal + QR)',
            sub: 'Desain sertifikat AI, import Excel peserta, & cetak PDF ber-QR SAH',
            onClick: () => activateNavTab('certificates')
          },
          {
            id: 'sheet-incoming',
            icon: uiIcon('inbox', 18),
            title: 'Catat & Foto Surat Masuk (Drive)',
            sub: 'Upload gambar/PDF atau jepret foto langsung tersimpan ke Google Drive',
            onClick: () => activateNavTab('incoming')
          },
          {
            id: 'sheet-acc',
            icon: uiIcon('clock', 18),
            title: pendingCount > 0 ? `Pantau Antrean ACC (${pendingCount} Menunggu)` : 'Status Antrean ACC Kepsek',
            sub: 'Cek persetujuan Kepala Sekolah secara real-time tanpa refresh',
            onClick: () => activateNavTab('acc-queue')
          },
          {
            id: 'sheet-vault',
            icon: uiIcon('layers', 18),
            title: 'Buka Gudang Template Surat',
            sub: 'Gunakan ulang template surat sekolah siap pakai',
            onClick: () => activateNavTab('vault')
          },
          {
            id: 'sheet-doc-vault',
            icon: uiIcon('vault', 18),
            title: 'Gudang Dokumen Massal (Semua Format)',
            sub: 'Simpan & kelola banyak file PDF, Word, Excel, PPT & dokumen lain',
            onClick: () => activateNavTab('doc-vault')
          },
          {
            id: 'sheet-analytics',
            icon: uiIcon('barChart', 18),
            title: 'Statistik & Laporan Rekapitulasi',
            sub: 'Grafik tren surat, pantau SLA ACC, & cetak laporan otomatis',
            onClick: () => activateNavTab('analytics')
          },
          {
            id: 'sheet-kasus',
            icon: uiIcon('userCheck', 18),
            title: 'Portal Pencatatan Kasus Siswa',
            sub: 'Catat kronologi kasus siswa & buat surat tindak lanjut',
            onClick: () => enterStudentCasesMode()
          }
        ];

    mobileFabSheet.innerHTML = `
      <div class="mobile-fab-sheet-card" role="dialog" aria-label="Menu Aksi Cepat">
        <div class="mobile-fab-sheet-handle"></div>
        <div class="mobile-fab-sheet-header">
          <div>
            <strong>${user?.role === 'kepsek' ? 'Menu Eksekutif Kepala Sekolah' : 'Aksi Cepat Persuratan'}</strong>
            <small>${user ? `${getRoleLabel(user.role)} (${user.username})` : ''}</small>
          </div>
          <button type="button" id="btn-close-fab-sheet" class="btn btn-sm btn-secondary">✕</button>
        </div>
        <div class="mobile-fab-sheet-list">
          ${actions.map(act => `
            <button type="button" class="mobile-fab-sheet-item ${act.highlight ? 'is-highlight' : ''}" data-sheet-act="${act.id}">
              <span class="mobile-fab-sheet-icon">${act.icon}</span>
              <span class="mobile-fab-sheet-text">
                <strong>${act.title}</strong>
                <small>${act.sub}</small>
              </span>
              <span class="mobile-fab-sheet-arrow">›</span>
            </button>
          `).join('')}
        </div>
      </div>
    `;
    mobileFabSheet.classList.remove('hidden');
    mobileFabSheet.setAttribute('aria-hidden', 'false');

    mobileFabSheet.querySelector('#btn-close-fab-sheet')?.addEventListener('click', closeMobileFabSheet);
    mobileFabSheet.onclick = (e) => {
      if (e.target === mobileFabSheet) closeMobileFabSheet();
    };
    actions.forEach(act => {
      mobileFabSheet.querySelector(`[data-sheet-act="${act.id}"]`)?.addEventListener('click', () => {
        closeMobileFabSheet();
        act.onClick();
      });
    });
  }

  mobileNotifBtn?.addEventListener('click', () => {
    setMobileMenuOpen(false);
    closeMobileFabSheet();
    closeMobileNavSheet();
    activateNavTab('acc-queue');
  });

  mobileFabBtn?.addEventListener('click', () => {
    setMobileMenuOpen(false);
    closeMobileNavSheet();
    if (mobileFabSheet && !mobileFabSheet.classList.contains('hidden')) {
      closeMobileFabSheet();
    } else {
      openMobileFabSheet();
    }
  });

  bottomNavEl?.querySelectorAll('[data-bottom-slot]').forEach(btn => {
    btn.addEventListener('click', () => {
      closeMobileFabSheet();
      const slot = btn.dataset.bottomSlot;
      const stNow = store.getState();
      const isKepsek = stNow.authUser?.role === 'kepsek';
      if (slot === 'menu') {
        if (mobileNavSheet && !mobileNavSheet.classList.contains('hidden')) {
          closeMobileNavSheet();
        } else {
          openMobileNavSheet();
        }
        return;
      }
      closeMobileNavSheet();
      if (slot === 'home') {
        activateNavTab('hub');
      } else if (slot === 'doc-vault') {
        activateNavTab('doc-vault');
      } else if (slot === 'acc') {
        activateNavTab('acc-queue');
      } else if (slot === 'ai-chat') {
        activateNavTab('ai-chat');
      } else if (slot === 'outgoing') {
        activateNavTab('outgoing');
      } else if (slot === 'settings') {
        activateNavTab('access');
      }
    });
  });

  mobileMenuBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    closeMobileFabSheet();
    if (mobileNavSheet && !mobileNavSheet.classList.contains('hidden')) {
      closeMobileNavSheet();
    } else {
      openMobileNavSheet();
    }
  });

  mobileMoreTabsBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    closeMobileFabSheet();
    if (mobileNavSheet && !mobileNavSheet.classList.contains('hidden')) {
      closeMobileNavSheet();
    } else {
      openMobileNavSheet();
    }
  });

  mobileUserChipEl?.addEventListener('click', () => {
    setMobileMenuOpen(false);
    closeMobileFabSheet();
    openMobileNavSheet();
  });

  mainContainer?.addEventListener('click', () => {
    if (appHeaderEl?.classList.contains('is-mobile-menu-open')) {
      setMobileMenuOpen(false);
    }
  });

  function renderMobileCanvasLockPanel(container) {
    const pendingCount = getPendingAccLetters(store.getState().outgoingLetters).length;
    container.innerHTML = `
      <div class="view-atmosphere">
        <div class="kepsek-mobile-lock-shell">
          <div class="kepsek-mobile-lock-card">
            <div class="kepsek-lock-icon-wrap">
              <span class="kepsek-lock-badge">${uiIcon('lock', 20)}</span>
              <span>${uiIcon('monitor', 26)}</span>
            </div>
            <h2>Akses Editor Word Pro Terkunci di Handphone</h2>
            <p class="kepsek-lock-desc">
              Untuk akun <strong>Kepala Sekolah</strong>, fitur pengeditan kanvas dokumen surat
              <strong>hanya dapat dibuka melalui Komputer Desktop, Laptop, atau PC</strong> guna menjaga tata letak kertas A4/F4 dan tanda tangan resmi tetap presisi.
            </p>
            <div class="kepsek-lock-info-box">
              Dari Handphone ini Anda tetap memiliki akses penuh untuk:
              meninjau &amp; meng-ACC antrean surat QR, melihat arsip Surat Keluar, dan mengatur Setelan Delegasi/Hak Akses.
            </div>
            <div class="kepsek-lock-actions">
              <button type="button" id="btn-lock-go-acc" class="btn btn-primary ${pendingCount > 0 ? 'acc-glow-btn' : ''}">
                ${uiIcon('shieldCheck', 16)} <span>Buka Antrean ACC Kepala Sekolah ${pendingCount > 0 ? `(${pendingCount} Perlu ACC)` : ''}</span>
              </button>
              <div class="kepsek-lock-sub-links">
                <button type="button" class="btn btn-sm btn-secondary" data-jump-tab="outgoing">${uiIcon('sendOut', 14)} <span>Surat Keluar</span></button>
                <button type="button" class="btn btn-sm btn-secondary" data-jump-tab="access">${uiIcon('shield', 14)} <span>Setelan &amp; Akses</span></button>
                <button type="button" class="btn btn-sm btn-secondary" data-jump-tab="school">${uiIcon('institution', 14)} <span>Profil Sekolah</span></button>
                <button type="button" class="btn btn-sm btn-secondary" data-jump-tab="settings">${uiIcon('key', 14)} <span>Gudang API</span></button>
              </div>
            </div>
          </div>
        </div>
      </div>
    `;
    const btnGoAcc = container.querySelector('#btn-lock-go-acc');
    if (btnGoAcc) btnGoAcc.onclick = () => activateNavTab('acc-queue');
    container.querySelectorAll('[data-jump-tab]').forEach(btn => {
      btn.onclick = () => activateNavTab(btn.dataset.jumpTab);
    });
  }

  function updateBottomNavActiveState(tabName) {
    const isKepsek = store.getState().authUser?.role === 'kepsek';
    if (mobileMoreTabsBtn) {
      const isTu = store.getState().authUser?.role === 'tu';
      const primaryTopTabs = isTu ? ['smart-canvas', 'acc-queue', 'outgoing'] : ['acc-queue', 'outgoing', 'vault'];
      mobileMoreTabsBtn.classList.toggle('has-active-child', !primaryTopTabs.includes(tabName));
    }
    if (!bottomNavEl) return;
    bottomNavEl.querySelectorAll('[data-bottom-slot]').forEach(btn => {
      const slot = btn.dataset.bottomSlot;
      let isActive = false;
      if (slot === 'home') {
        isActive = tabName === 'hub' || tabName === 'mobile-home';
      } else if (slot === 'doc-vault') {
        isActive = tabName === 'doc-vault';
      } else if (slot === 'acc') {
        isActive = tabName === 'acc-queue';
      } else if (slot === 'ai-chat') {
        isActive = tabName === 'ai-chat';
      } else if (slot === 'menu') {
        const primaryBottom = ['hub', 'mobile-home', 'doc-vault', 'ai-chat'];
        isActive = !primaryBottom.includes(tabName);
      } else if (slot === 'settings') {
        isActive = tabName === 'access' || tabName === 'settings' || tabName === 'school' || tabName === 'vault' || tabName === 'incoming';
      }
      btn.classList.toggle('active', isActive);
    });
  }

  function activateNavTab(rawTabName) {
    const tabName = rawTabName === 'canvas' ? 'smart-canvas' : rawTabName;
    const curUser = store.getState()?.authUser;
    if (isWalasUser(curUser) && tabName !== 'hub' && tabName !== 'smart-canvas' && tabName !== 'about') {
      setMobileMenuOpen(false);
      closeMobileFabSheet();
      closeMobileNavSheet();
      enterStudentCasesMode();
      return;
    }
    if (tabName === 'certificates') {
      setMobileMenuOpen(false);
      closeMobileFabSheet();
      closeMobileNavSheet();
      enterCertificatesMode();
      return;
    }
    if (tabName === 'outgoing' || tabName === 'acc-queue') {
      void store.flushPendingQrPlacementSync?.();
    }
    currentTab = tabName;
    if (document.body) {
      document.body.dataset.activeTab = tabName;
      document.body.classList.toggle('is-hub-mode', tabName === 'hub');
    }
    try {
      if (typeof sessionStorage !== 'undefined') {
        const uid = store.getState()?.authUser?.id || 'anon';
        sessionStorage.setItem(`docbuilder_active_tab__${uid}`, tabName);
      }
    } catch {}
    if (typeof store.setState === 'function') store.setState({ activeTab: tabName }, false);
    setMobileMenuOpen(false);
    closeMobileFabSheet();
    closeMobileNavSheet();
    let activeTabBtn = null;
    navTabs.forEach(t => {
      t.classList.remove('active', 'btn-primary', 'btn-secondary');
      if (t.dataset.tab === tabName) {
        t.classList.add('active');
        activeTabBtn = t;
      }
    });
    updateBottomNavActiveState(tabName);
    syncHeaderDocTitleFromStore();
    layoutDesktopModuleNav();
    if (activeTabBtn && typeof activeTabBtn.scrollIntoView === 'function' && window.innerWidth <= 860) {
      try {
        activeTabBtn.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
      } catch {}
    }
    renderTab(tabName, mainContainer);
    if ((tabName === 'outgoing' || tabName === 'acc-queue') && getStoredAuthToken()) {
      void forcePollNow({ lite: true });
    }
  }

  navTabs.forEach(tab => {
    tab.addEventListener('click', () => {
      const targetTab = tab.dataset.tab;
      activateNavTab(targetTab);
    });
  });

  function renderTab(tabName, container) {
    container.innerHTML = '';
    const canvasLocked = isCanvasLockedForUser(store.getState().authUser);
    switch (tabName) {
      case 'hub':
        renderAppHubView(container, {
          onNavigateTab: activateNavTab,
          onEnterCertificates: enterCertificatesMode,
          onEnterStudentCases: enterStudentCasesMode,
          onLogout: () => logoutBtn?.click()
        });
        break;
      case 'mobile-home':
        renderMobileHomeView(container, {
          onNavigateTab: activateNavTab,
          onOpenMenuSheet: openMobileNavSheet,
          onEnterKasus: enterStudentCasesMode
        });
        break;
      case 'canvas':
      case 'smart-canvas':
        if (canvasLocked) {
          renderMobileCanvasLockPanel(container);
        } else {
          renderSmartWordCanvas(container);
        }
        break;
      case 'ai-chat':
        renderAiChatWorkspace(container, { onNavigateTab: activateNavTab });
        break;
      case 'mail-merge':
        renderMailMergeView(container, { onNavigateTab: activateNavTab });
        break;
      case 'certificates':
        enterCertificatesMode();
        break;
      case 'acc-queue':
        renderAccApprovalView(container, { onNavigateTab: activateNavTab });
        break;
      case 'outgoing':
        renderOutgoingLettersView(container);
        break;
      case 'incoming':
        renderIncomingLettersView(container);
        break;
      case 'vault':
        renderVaultView(container);
        break;
      case 'doc-vault':
        renderGeneralDocsView(container);
        break;
      case 'analytics':
        renderAnalyticsView(container, { onNavigateTab: activateNavTab });
        break;
      case 'settings-hub':
        renderSettingsHubView(container, { onNavigateTab: activateNavTab });
        break;
      case 'school':
        renderSettingsHubView(container, { initialSection: 'school', onNavigateTab: activateNavTab });
        break;
      case 'settings':
        renderSettingsHubView(container, { initialSection: 'api', onNavigateTab: activateNavTab });
        break;
      case 'access':
        renderSettingsHubView(container, { initialSection: 'access', onNavigateTab: activateNavTab });
        break;
      case 'about':
        renderAboutView(container, { onNavigateTab: activateNavTab });
        break;
      default:
        if (canvasLocked) {
          renderAccApprovalView(container, { onNavigateTab: activateNavTab });
        } else {
          renderSmartWordCanvas(container);
        }
    }
    renderLiveAccTray({ onNavigateToAccQueue: () => activateNavTab('acc-queue') });
  }

  function updateHeaderSessionUi(state) {
    syncGlobalPrintPageStyle(state.letterOptions);
    const user = state.authUser;
    const activeUnit = store.getActiveUnitId();
    const isKepsek = user?.role === 'kepsek';
    const canvasLocked = isCanvasLockedForUser(user);
    const pendingList = getPendingAccLetters(state.outgoingLetters || []);

    if (brandSubtitleEl) {
      brandSubtitleEl.textContent = 'AI Document Editor';
    }

    document.body.classList.toggle('role-kepsek', Boolean(isKepsek));
    document.body.classList.toggle('role-tu', user?.role === 'tu');
    document.body.classList.toggle('role-walas', user?.role === 'walas');
    document.body.classList.toggle('kepsek-mobile-locked', Boolean(canvasLocked));
    document.body.classList.toggle('is-logged-in', Boolean(user));

    if (headerCasePortalBtn) {
      headerCasePortalBtn.classList.toggle('hidden', !user);
    }

    navTabs.forEach(t => {
      if (t.dataset.tab === 'certificates') {
        t.classList.add('hidden');
        return;
      }
      if (isWalasUser(user)) {
        const allowedForWalas = t.dataset.tab === 'hub' || t.dataset.tab === 'smart-canvas' || t.dataset.tab === 'about';
        t.classList.toggle('hidden', !allowedForWalas);
      } else {
        t.classList.remove('hidden');
      }
    });

    if (bottomHomeLabelEl) {
      bottomHomeLabelEl.textContent = 'Beranda';
    }
    if (bottomFabLabelEl) {
      bottomFabLabelEl.textContent = isKepsek ? 'Menu Cepat' : 'Buat Surat';
    }
    updateBottomNavActiveState(currentTab);

    navTabs.forEach(t => {
      if (t.dataset.tab === 'canvas' || t.dataset.tab === 'smart-canvas') {
        t.classList.toggle('is-locked-mobile', Boolean(canvasLocked));
        if (canvasLocked) {
          t.title = 'Terkunci di Handphone — Gunakan Komputer Desktop/Laptop/PC';
        }
      }
    });

    if (accNavBadgeEl) {
      if (user && pendingList.length > 0) {
        accNavBadgeEl.textContent = String(pendingList.length);
        accNavBadgeEl.classList.remove('hidden');
        accNavBadgeEl.classList.toggle('is-glowing', user.role === 'kepsek' || user.role === 'admin');
        accNavBadgeEl.classList.toggle('is-waiting', user.role === 'tu');
      } else {
        accNavBadgeEl.classList.add('hidden');
        accNavBadgeEl.classList.remove('is-glowing', 'is-waiting');
      }
    }

    if (mobileMenuBadgeEl) {
      if (user && pendingList.length > 0) {
        mobileMenuBadgeEl.textContent = String(pendingList.length);
        mobileMenuBadgeEl.classList.remove('hidden');
        mobileMenuBadgeEl.classList.toggle('is-glowing', user.role === 'kepsek' || user.role === 'admin');
      } else {
        mobileMenuBadgeEl.classList.add('hidden');
        mobileMenuBadgeEl.classList.remove('is-glowing');
      }
    }

    if (bottomAccBadgeEl) {
      if (user && pendingList.length > 0) {
        bottomAccBadgeEl.textContent = String(pendingList.length);
        bottomAccBadgeEl.classList.remove('hidden');
      } else {
        bottomAccBadgeEl.classList.add('hidden');
      }
    }

    if (headerNotifBadgeEl) {
      if (user && pendingList.length > 0) {
        headerNotifBadgeEl.textContent = String(pendingList.length);
        headerNotifBadgeEl.classList.remove('hidden');
      } else {
        headerNotifBadgeEl.classList.add('hidden');
      }
    }

    if (!user) {
      unitWrapEl?.classList.add('hidden');
      userPillBtn?.classList.add('hidden');
      headerNotifBtn?.classList.add('hidden');
      mobileNotifBtn?.classList.add('hidden');
      mobileUserChipEl?.classList.add('hidden');
      logoutBtn?.classList.add('hidden');
      renderLiveAccTray({ onNavigateToAccQueue: () => activateNavTab('acc-queue') });
      return;
    }

    if (unitWrapEl) {
      unitWrapEl.classList.remove('hidden');
      unitSelectEl?.classList.add('hidden');
      if (unitBadgeEl) {
        unitBadgeEl.classList.remove('hidden');
        if (unitBadgeTextEl) unitBadgeTextEl.textContent = 'SMP & SMK IT Al-Hawari';
        unitBadgeEl.title = 'Ruang Kerja Terpadu SMP & SMK IT Al-Hawari';
      }
    }

    if (userRoleBadge) {
      userRoleBadge.textContent = `${getRoleLabel(user.role)}`;
    }
    if (userMenuNameEl) {
      userMenuNameEl.textContent = `${user.displayName || user.username}`;
    }
    if (userMenuSubEl) {
      userMenuSubEl.textContent = `${getRoleLabel(user.role)} (${user.username})`;
    }
    if (userPillBtn) {
      userPillBtn.title = `${getRoleLabel(user.role)} (${user.username}) • Klik untuk membuka menu akun`;
    }
    if (mobileUserChipLabelEl) {
      mobileUserChipLabelEl.textContent = `SMP/SMK • ${user.username}`;
    }
    if (syncDotEl) {
      if (state.cloudSyncState === 'syncing' || state.privateSyncState === 'saving') {
        syncDotEl.textContent = 'Sync';
        syncDotEl.title = 'Menyinkronkan ruang kerja...';
        if (autosaveTextEl) autosaveTextEl.textContent = 'Menyimpan...';
      } else if (state.cloudSyncState === 'error') {
        syncDotEl.textContent = 'Offline';
        syncDotEl.title = 'Sinkron cloud tertunda (tersimpan lokal)';
        if (autosaveTextEl) autosaveTextEl.textContent = 'Tersimpan lokal';
      } else if (state.driveStatus?.configured) {
        syncDotEl.textContent = 'Drive';
        syncDotEl.title = 'Ruang kerja privat tersimpan & Drive terhubung';
        if (autosaveTextEl) autosaveTextEl.textContent = 'Tersimpan otomatis';
      } else {
        syncDotEl.textContent = 'Cloud';
        syncDotEl.title = 'Ruang kerja privat tersimpan di Cloud';
        if (autosaveTextEl) autosaveTextEl.textContent = 'Tersimpan otomatis';
      }
    }
    if (mobileSyncDotEl) {
      mobileSyncDotEl.textContent = (state.cloudSyncState === 'syncing' || state.privateSyncState === 'saving')
        ? '•••'
        : state.cloudSyncState === 'error'
        ? '!'
        : '✓';
    }
    unitWrapEl?.classList.remove('hidden');
    userPillBtn?.classList.remove('hidden');
    headerNotifBtn?.classList.remove('hidden');
    mobileNotifBtn?.classList.remove('hidden');
    mobileUserChipEl?.classList.remove('hidden');
    logoutBtn?.classList.remove('hidden');
    saveCachedUserSummary(user);
    syncHeaderDocTitleFromStore();
    layoutDesktopModuleNav();
    renderLiveAccTray({ onNavigateToAccQueue: () => activateNavTab('acc-queue') });
  }

  store.subscribe(updateHeaderSessionUi);

  window.addEventListener('docbuilder:outgoing-updated', () => {
    updateHeaderSessionUi(store.getState());
    renderLiveAccTray({ onNavigateToAccQueue: () => activateNavTab('acc-queue') });
    if (currentTab === 'acc-queue') {
      const activeInput = document.activeElement && ['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement.tagName);
      const openModal = Boolean(mainContainer.querySelector('.modal-overlay:not(.hidden)'));
      if (!activeInput && !openModal) {
        renderTab('acc-queue', mainContainer);
      }
    }
  });

  unitSelectEl?.addEventListener('change', async (e) => {
    const nextUnit = e.target.value;
    const curUnit = store.getActiveUnitId();
    if (!nextUnit || nextUnit === curUnit) return;
    unitSelectEl.disabled = true;
    try {
      await store.flushPrivateWorkspaceNow();
      stopLiveSync();
      resetAccTrayNotifications();
      setActiveWorkspaceUnitId(nextUnit);
      const bootRes = await fetchWorkspaceBootstrap(nextUnit);
      if (bootRes.ok) {
        store.applyRemoteBootstrap(bootRes);
        startLiveSync(bootRes.syncRev);
        updateHeaderSessionUi(store.getState());
        renderTab(currentTab, mainContainer);
        showToast(`Beralih ke ruang kerja ${getUnitDisplayName(nextUnit)}.`, 'success');
      } else {
        setActiveWorkspaceUnitId(curUnit);
        unitSelectEl.value = curUnit;
        showToast(bootRes.error || 'Gagal berpindah unit sekolah.', 'error');
      }
    } finally {
      unitSelectEl.disabled = false;
    }
  });

  if (typeof document !== 'undefined') {
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'hidden') {
        store.flushPrivateWorkspaceNow();
      }
    });
  }

  userPillBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    setMobileMenuOpen(false);
    if (userMenuEl) {
      const isHidden = userMenuEl.classList.toggle('hidden');
      userPillBtn.setAttribute('aria-expanded', isHidden ? 'false' : 'true');
    } else {
      activateNavTab('access');
    }
  });

  function enterStudentCasesMode() {
    if (!appRootEl || !studentCasesHostEl) return;
    if (activeAppMode === 'word' && currentTab) lastTabBeforePortal = currentTab;
    activeAppMode = 'kasus';
    if (document.body) document.body.dataset.appMode = 'kasus';
    appRootEl.classList.add('hidden');
    studentCasesHostEl.classList.remove('hidden');
    try {
      const nextUrl = new URL(window.location.href);
      nextUrl.searchParams.set('app', 'kasus');
      window.history.replaceState(null, '', nextUrl.toString());
    } catch {}
    renderStudentCasesPortal(studentCasesHostEl, {
      onExitToWord: () => exitStudentCasesMode(lastTabBeforePortal || 'hub'),
      onOpenInWordPro: () => exitStudentCasesMode('smart-canvas'),
      onLogout: () => logoutBtn?.click()
    });
  }

  function exitStudentCasesMode(targetTab = null) {
    if (!appRootEl || !studentCasesHostEl) return;
    activeAppMode = 'word';
    if (document.body) document.body.dataset.appMode = 'word';
    studentCasesHostEl.classList.add('hidden');
    studentCasesHostEl.innerHTML = '';
    appRootEl.classList.remove('hidden');
    try {
      const nextUrl = new URL(window.location.href);
      nextUrl.searchParams.delete('app');
      window.history.replaceState(null, '', nextUrl.toString());
    } catch {}
    if (targetTab) {
      activateNavTab(targetTab);
    } else {
      layoutDesktopModuleNav();
    }
  }

  headerCasePortalBtn?.addEventListener('click', () => enterStudentCasesMode());

  function enterCertificatesMode() {
    if (!appRootEl || !certificatesHostEl) return;
    if (activeAppMode === 'word' && currentTab) lastTabBeforePortal = currentTab;
    if (activeAppMode === 'kasus' && studentCasesHostEl) {
      studentCasesHostEl.classList.add('hidden');
      studentCasesHostEl.innerHTML = '';
    }
    activeAppMode = 'sertifikat';
    if (document.body) document.body.dataset.appMode = 'sertifikat';
    appRootEl.classList.add('hidden');
    certificatesHostEl.classList.remove('hidden');
    try {
      const nextUrl = new URL(window.location.href);
      nextUrl.searchParams.set('app', 'sertifikat');
      window.history.replaceState(null, '', nextUrl.toString());
    } catch {}
    renderCertificatesPortal(certificatesHostEl, {
      onExitToWord: () => exitCertificatesMode(lastTabBeforePortal || 'smart-canvas'),
      onExitToHub: () => exitCertificatesMode('hub')
    });
  }

  function exitCertificatesMode(targetTab = null) {
    if (!appRootEl || !certificatesHostEl) return;
    activeAppMode = 'word';
    if (document.body) document.body.dataset.appMode = 'word';
    certificatesHostEl.classList.add('hidden');
    certificatesHostEl.innerHTML = '';
    appRootEl.classList.remove('hidden');
    try {
      const nextUrl = new URL(window.location.href);
      nextUrl.searchParams.delete('app');
      window.history.replaceState(null, '', nextUrl.toString());
    } catch {}
    if (targetTab) {
      activateNavTab(targetTab);
    } else {
      layoutDesktopModuleNav();
    }
  }

  headerCertPortalBtn?.addEventListener('click', () => enterCertificatesMode());

  // Tautkan otomatis Surat Keluar yang baru saja dibuat/diajukan dari Portal Kasus Siswa
  window.addEventListener('docbuilder:outgoing-updated', (ev) => {
    const detail = ev?.detail || {};
    if (detail.action !== 'add' || !detail.item) return;
    const pendingLink = store.getState().pendingCaseLetterLink;
    if (!pendingLink?.caseId) return;
    const updatedCase = store.linkOutgoingToStudentCaseLocal(pendingLink.caseId, detail.item);
    if (updatedCase) {
      void saveStudentCaseCloud(updatedCase, { unitId: updatedCase.unitId });
    }
  });

  store.subscribe(() => {
    if (activeAppMode === 'kasus' && studentCasesHostEl && !studentCasesHostEl.classList.contains('hidden')) {
      // Refresh ringan jika user tidak sedang mengetik di modal kasus
      const openModal = studentCasesHostEl.querySelector('.modal-overlay:not(.hidden)');
      const activeTag = document.activeElement?.tagName;
      if (!openModal && activeTag !== 'INPUT' && activeTag !== 'TEXTAREA' && activeTag !== 'SELECT') {
        renderStudentCasesPortal(studentCasesHostEl, {
          onExitToWord: () => exitStudentCasesMode(),
          onOpenInWordPro: () => exitStudentCasesMode('smart-canvas'),
          onLogout: () => logoutBtn?.click()
        });
      }
    }
  });

  const requireLoginPrompt = (msg = '') => {
    if (activeAppMode === 'kasus') exitStudentCasesMode();
    if (activeAppMode === 'sertifikat') exitCertificatesMode();
    setMobileMenuOpen(false);
    renderLoginView(mainContainer, {
      statusMessage: msg,
      onAuthenticated: () => {
        openInitialTab();
      }
    });
  };

  logoutBtn?.addEventListener('click', async () => {
    setMobileMenuOpen(false);
    if (!confirm('Keluar dari akun aktif sekarang?')) return;
    await store.flushPrivateWorkspaceNow();
    stopLiveSync();
    resetAccTrayNotifications();
    saveCachedUserSummary(null);
    clearActiveWorkspaceUnitId();
    store.clearAuthState();
    mainContainer.innerHTML = '';
    requireLoginPrompt('Anda telah keluar. Silakan login kembali dengan akun Administrator Yayasan, Kepala Sekolah, atau TU.');
  });

  onWorkspaceUnauthorized((errMsg) => {
    stopLiveSync();
    resetAccTrayNotifications();
    saveCachedUserSummary(null);
    clearActiveWorkspaceUnitId();
    store.clearAuthState();
    requireLoginPrompt(errMsg || 'Sesi Anda telah berakhir. Silakan login kembali.');
  });

  // Pengecekan ACC Ringan Non-Destruktif (hanya update status ACC tanpa mengganggu kanvas/ruang kerja)
  initLiveSync({
    onDeltaApplied: ({ transitions } = {}) => {
      const user = store.getState().authUser;
      const canApprove = user?.role === 'kepsek' || user?.role === 'admin';

      for (const item of (transitions?.approved || [])) {
        recordCompletedAccForTray(item, 'approved');
        showToast(`Surat #${String(item.sequenceNumber || 0).padStart(3, '0')} (${item.nomorSurat}) telah DI-ACC Kepala Sekolah! Barcode QR siap dicetak.`, 'success');
      }
      for (const item of (transitions?.rejected || [])) {
        recordCompletedAccForTray(item, 'rejected');
        showToast(`Pengajuan ACC Surat #${String(item.sequenceNumber || 0).padStart(3, '0')} ditolak Kepala Sekolah.`, 'warning');
      }
      for (const item of (transitions?.newRequests || [])) {
        if (canApprove) {
          showToast(`Permintaan ACC baru: ${item.title} (#${String(item.sequenceNumber || 0).padStart(3, '0')})`, 'info');
        }
      }

      const activeInput = document.activeElement && ['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement.tagName);
      const openModal = Boolean(mainContainer.querySelector('.modal-overlay:not(.hidden)'));
      if (!activeInput && !openModal && (currentTab === 'acc-queue' || currentTab === 'outgoing')) {
        renderTab(currentTab, mainContainer);
      } else {
        renderLiveAccTray({ onNavigateToAccQueue: () => activateNavTab('acc-queue') });
      }
    }
  });

  window.addEventListener('docbuilder:cloud-sync-error', (ev) => {
    const detail = ev?.detail || {};
    const msg = detail.hasVaultPatch
      ? `Pembaruan Gudang Surat tersimpan di browser ini, namun gagal tersinkron ke server cloud (${detail.error || 'jaringan/ukuran'}). Coba simpan ulang atau periksa koneksi.`
      : `Gagal menyinkronkan data ke server cloud (${detail.error || 'gangguan jaringan'}).`;
    showToast(msg, 'error');
  });

  window.addEventListener('resize', () => {
    layoutDesktopModuleNav();
    const user = store.getState().authUser;
    if (window.innerWidth > 860 && currentTab === 'mobile-home') {
      activateNavTab('hub');
      return;
    }
    const lockedNow = isCanvasLockedForUser(user);
    if (lockedNow !== lastMobileLockState) {
      lastMobileLockState = lockedNow;
      updateHeaderSessionUi(store.getState());
      if (currentTab === 'canvas' || currentTab === 'smart-canvas') {
        renderTab(currentTab, mainContainer);
      }
    }
  });

  // 2. Header Quick Download (Mendukung Pilihan QR vs TTD Manual pada Kanvas & Word Pro)
  document.getElementById('header-btn-download').addEventListener('click', async () => {
    if (isCanvasLockedForUser(store.getState().authUser) && (currentTab === 'canvas' || currentTab === 'smart-canvas')) {
      showToast('Kanvas editor terkunci di Handphone. Unduh dokumen melalui Antrean ACC atau Surat Keluar.', 'info');
      return;
    }
    if (currentTab === 'mail-merge') {
      const mmDocxBtn = mainContainer.querySelector('#mm-btn-export-combined-docx');
      if (mmDocxBtn) {
        mmDocxBtn.click();
        return;
      }
    }
    if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      triggerSmartCanvasDownloadWithChoice();
      return;
    }

    const docModel = getActiveSmartDocModel() || store.getState().document;
    showToast('Menyusun berkas Word .docx resmi...', 'info');
    try {
      const blob = await renderDocx(docModel, 'blob');
      const safeTitle = (docModel.meta?.title || 'surat_dinas')
        .replace(/[^a-zA-Z0-9_\-]/g, '_')
        .slice(0, 45);
      downloadFile(blob, `${safeTitle}.docx`);
      showToast('Berkas .docx berhasil diunduh.', 'success');
    } catch (err) {
      showToast(`Gagal mengunduh: ${err.message}`, 'error');
    }
  });

  // 3. Header Quick Print & Pratinjau PDF Vektor 1:1
  document.getElementById('header-btn-preview-print')?.addEventListener('click', () => {
    if (isCanvasLockedForUser(store.getState().authUser) && (currentTab === 'canvas' || currentTab === 'smart-canvas')) {
      showToast('Kanvas editor terkunci di Handphone. Pratinjau dokumen melalui Antrean ACC atau Surat Keluar.', 'info');
      return;
    }
    if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      triggerSmartCanvasPrintPreview();
      return;
    }
    showToast('Buka Word Pro untuk melihat Pratinjau Cetak PDF Vektor 1:1.', 'info');
  });

  document.getElementById('header-btn-print').addEventListener('click', () => {
    if (isCanvasLockedForUser(store.getState().authUser) && (currentTab === 'canvas' || currentTab === 'smart-canvas')) {
      showToast('Kanvas editor terkunci di Handphone. Cetak dokumen melalui Antrean ACC atau Surat Keluar.', 'info');
      return;
    }
    if (currentTab === 'mail-merge') {
      const mmPrintBtn = mainContainer.querySelector('#mm-btn-print-all');
      if (mmPrintBtn) {
        mmPrintBtn.click();
        return;
      }
    }
    if (currentTab === 'analytics') {
      const statsPrintBtn = mainContainer.querySelector('#btn-stats-print-pdf');
      if (statsPrintBtn) {
        statsPrintBtn.click();
        return;
      }
    }
    if (currentTab === 'smart-canvas' || currentTab === 'canvas') {
      triggerSmartCanvasPrintWithChoice();
      return;
    }
    runSafeWindowPrint();
  });

  function openInitialTab() {
    hideLoginView();
    const stNow = store.getState();
    const sp = new URLSearchParams(window.location.search);
    const requestedApp = sp.get('app');
    const requestedRaw = sp.get('tab');
    const requestedTab = requestedRaw === 'canvas' ? 'smart-canvas' : requestedRaw;
    let savedSessionTab = '';
    try {
      if (!requestedTab && typeof sessionStorage !== 'undefined') {
        const uid = stNow.authUser?.id || 'anon';
        savedSessionTab = sessionStorage.getItem(`docbuilder_active_tab__${uid}`) || '';
      }
    } catch {}
    const candidateTab = requestedTab || savedSessionTab;
    const isValidCandidate = Boolean(
      candidateTab &&
      (candidateTab === 'hub' ||
        candidateTab === 'mobile-home' ||
        candidateTab === 'settings-hub' ||
        candidateTab === 'school' ||
        candidateTab === 'settings' ||
        candidateTab === 'access' ||
        document.querySelector(`.nav-tab[data-tab="${CSS.escape(candidateTab)}"]`))
    );
    const isKepsek = stNow.authUser?.role === 'kepsek';
    const isWalas = isWalasUser(stNow.authUser);
    const preferHub = getPreferredStartPage() === 'hub';
    const target = isValidCandidate
      ? candidateTab
      : isWalas
      ? 'hub'
      : preferHub
      ? 'hub'
      : isKepsek
      ? 'acc-queue'
      : 'smart-canvas';
    lastMobileLockState = isCanvasLockedForUser(stNow.authUser);
    updateHeaderSessionUi(stNow);
    activateNavTab(target);
    startLiveSync(stNow.syncRev);
    if (requestedApp === 'kasus' || (isWalas && !requestedTab)) {
      enterStudentCasesMode();
    } else if (requestedApp === 'sertifikat' && !isWalas) {
      enterCertificatesMode();
    }
  }

  // Inisialisasi PWA (Service Worker & Install App Prompt)
  initPwa();

  const existingToken = getStoredAuthToken();
  if (!existingToken) {
    requireLoginPrompt();
    return;
  }

  // Verifikasi & tarik data unit + ruang kerja pribadi akun dari server
  const cachedSummary = getCachedUserSummary();
  if (cachedSummary) {
    const fallbackUnit = cachedSummary.unitId === 'smp' ? 'smp' : (cachedSummary.unitId === 'smk' ? 'smk' : getActiveWorkspaceUnitId());
    setActiveWorkspaceUnitId(fallbackUnit);
    store.setAuthSessionData({ user: cachedSummary, unitId: fallbackUnit });
  }
  const bootRes = await fetchWorkspaceBootstrap(getActiveWorkspaceUnitId());
  if (bootRes.ok) {
    store.applyRemoteBootstrap(bootRes);
    openInitialTab();
  } else if (bootRes.offline && cachedSummary) {
    showToast('Mode offline aktif menggunakan data tersimpan lokal. Sinkron ulang saat online.', 'warning');
    openInitialTab();
  } else {
    clearStoredAuthToken();
    clearActiveWorkspaceUnitId();
    saveCachedUserSummary(null);
    store.clearAuthState();
    requireLoginPrompt(bootRes.error || 'Sesi login berakhir, silakan masuk kembali.');
  }
}
