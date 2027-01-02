/**
 * js/ui/settingsHubView.js - Halaman Pengaturan Terpusat (Full-Screen, Tanpa Header Global)
 * Menyatukan Profil & Kop Sekolah, Gudang API Multi-Provider, Akses & Google Drive,
 * Backup & Restore Cloud (Admin), dan Preferensi Aplikasi dalam satu shell responsif.
 */

import { store } from '../state.js';
import { getRoleLabel, isWalasUser } from '../auth/permissions.js';
import { renderSchoolProfileView } from './schoolProfileView.js';
import { renderSettingsView, renderBackupRestorePanel, getSavedApiViewMode, saveApiViewMode } from './settingsView.js';
import { renderAccessControlView } from './accessControlView.js';
import { getPreferredStartPage, setPreferredStartPage } from './appHubView.js';
import { showToast } from './notification.js';
import { uiIcon } from './icons.js';

const SETTINGS_SECTION_KEY = 'ai_docbuilder_settings_section_v1';

function getSectionsForUser(user) {
  const isAdmin = user?.role === 'admin';
  const isWalas = isWalasUser(user);

  const items = [
    {
      id: 'school',
      label: 'Profil & Kop',
      subtitle: 'Identitas sekolah, logo, kop surat, pejabat penandatangan, dan penomoran.',
      icon: 'school',
      group: 'Institusi',
      visible: !isWalas
    },
    {
      id: 'api',
      label: 'Gudang API',
      subtitle: 'Koneksi multi-provider AI, model aktif, uji latensi, dan mode List/Card.',
      icon: 'key',
      group: 'Sistem & AI',
      visible: !isWalas
    },
    {
      id: 'access',
      label: 'Akses & Drive',
      subtitle: 'Kelola akun pengguna, delegasi peran, SIMDIK, dan sinkronisasi Google Drive.',
      icon: 'shieldCheck',
      group: 'Sistem & AI',
      visible: !isWalas
    },
    {
      id: 'backup',
      label: 'Backup & Restore',
      subtitle: 'Ekspor cadangan penuh (.json.gz / .enc AES-256) dan pemulihan cloud 1-klik.',
      icon: 'database',
      group: 'Keamanan',
      visible: isAdmin
    },
    {
      id: 'preferences',
      label: 'Preferensi',
      subtitle: 'Halaman awal saat membuka aplikasi dan default tampilan Gudang API.',
      icon: 'sliders',
      group: 'Tampilan',
      visible: true
    }
  ];

  return items.filter(item => item.visible);
}

function resolveInitialSection(requested, sections) {
  const validIds = new Set(sections.map(s => s.id));
  if (requested && validIds.has(requested)) return requested;
  try {
    const saved = sessionStorage.getItem(SETTINGS_SECTION_KEY);
    if (saved && validIds.has(saved)) return saved;
  } catch {}
  return sections[0]?.id || 'preferences';
}

function saveSection(sectionId) {
  try {
    sessionStorage.setItem(SETTINGS_SECTION_KEY, sectionId);
  } catch {}
}

function renderPreferencesPanel(container) {
  const startPage = getPreferredStartPage();
  const apiView = getSavedApiViewMode();

  container.innerHTML = `
    <div class="sh-section-intro">
      <div class="sh-section-title-row">
        <h2>Preferensi Aplikasi</h2>
      </div>
      <p>Sesuaikan halaman awal saat membuka AI DocBuilder dan tampilan default di perangkat ini.</p>
    </div>

    <div class="sh-pref-grid">
      <section class="sh-pref-card">
        <div class="sh-pref-head">
          <div class="sh-pref-icon">${uiIcon('grid', 17)}</div>
          <div>
            <h3>Halaman Awal Saat Login</h3>
            <p>Pilih tampilan pertama yang terbuka setiap kali Anda masuk ke sistem.</p>
          </div>
        </div>
        <div class="sh-pref-options" role="radiogroup" aria-label="Halaman awal">
          <label class="sh-radio-tile ${startPage === 'hub' ? 'is-selected' : ''}">
            <input type="radio" name="pref-start-page" value="hub" ${startPage === 'hub' ? 'checked' : ''}>
            <div>
              <strong>Beranda Portal Aplikasi</strong>
              <small>Menampilkan pilihan Word Pro, Mail Merge, CertiPro, Kasus Siswa, dan pintasan arsip.</small>
            </div>
          </label>
          <label class="sh-radio-tile ${startPage === 'smart-canvas' ? 'is-selected' : ''}">
            <input type="radio" name="pref-start-page" value="smart-canvas" ${startPage === 'smart-canvas' ? 'checked' : ''}>
            <div>
              <strong>Langsung ke Word Pro</strong>
              <small>Cocok jika Anda paling sering langsung mengetik atau mengedit surat dinas.</small>
            </div>
          </label>
        </div>
      </section>

      <section class="sh-pref-card">
        <div class="sh-pref-head">
          <div class="sh-pref-icon">${uiIcon('key', 17)}</div>
          <div>
            <h3>Tampilan Default Gudang API</h3>
            <p>Atur tata letak standar saat membuka menu Gudang API Multi-Provider.</p>
          </div>
        </div>
        <div class="sh-pref-options" role="radiogroup" aria-label="Tampilan default Gudang API">
          <label class="sh-radio-tile ${apiView === 'card' ? 'is-selected' : ''}">
            <input type="radio" name="pref-api-view" value="card" ${apiView === 'card' ? 'checked' : ''}>
            <div>
              <strong>Mode Card (Grid 3 Kolom)</strong>
              <small>Ringkas secara visual dan nyaman untuk membandingkan status tiap provider AI.</small>
            </div>
          </label>
          <label class="sh-radio-tile ${apiView === 'list' ? 'is-selected' : ''}">
            <input type="radio" name="pref-api-view" value="list" ${apiView === 'list' ? 'checked' : ''}>
            <div>
              <strong>Mode List (Baris Penuh)</strong>
              <small>Ideal saat jumlah koneksi API banyak dan Anda ingin membaca endpoint penuh.</small>
            </div>
          </label>
        </div>
      </section>
    </div>
  `;

  container.querySelectorAll('input[name="pref-start-page"]').forEach(input => {
    input.addEventListener('change', () => {
      const next = input.value === 'smart-canvas' ? 'smart-canvas' : 'hub';
      setPreferredStartPage(next);
      container.querySelectorAll('input[name="pref-start-page"]').forEach(el => {
        el.closest('.sh-radio-tile')?.classList.toggle('is-selected', el.checked);
      });
      showToast(
        next === 'hub'
          ? 'Halaman awal disetel ke Beranda Portal.'
          : 'Halaman awal disetel langsung ke Word Pro.',
        'success'
      );
    });
  });

  container.querySelectorAll('input[name="pref-api-view"]').forEach(input => {
    input.addEventListener('change', () => {
      const next = input.value === 'list' ? 'list' : 'card';
      saveApiViewMode(next);
      container.querySelectorAll('input[name="pref-api-view"]').forEach(el => {
        el.closest('.sh-radio-tile')?.classList.toggle('is-selected', el.checked);
      });
      showToast(`Tampilan default Gudang API disetel ke mode ${next === 'list' ? 'List' : 'Card'}.`, 'success');
    });
  });
}

function escapeHtml(str) {
  const div = document.createElement('div');
  div.textContent = String(str ?? '');
  return div.innerHTML;
}

export function renderSettingsHubView(container, { initialSection = null, onNavigateTab = null } = {}) {
  if (!container) return;

  const state = store.getState();
  const user = state.authUser;
  const sections = getSectionsForUser(user);
  let activeSectionId = resolveInitialSection(initialSection, sections);
  saveSection(activeSectionId);

  const roleText = getRoleLabel(user);

  const groupedNavHtml = (() => {
    const groups = [];
    for (const sec of sections) {
      let grp = groups.find(g => g.name === sec.group);
      if (!grp) {
        grp = { name: sec.group, items: [] };
        groups.push(grp);
      }
      grp.items.push(sec);
    }
    return groups.map(grp => `
      <div class="sh-nav-group">
        <span class="sh-nav-group-label">${escapeHtml(grp.name)}</span>
        ${grp.items.map(sec => `
          <button type="button" class="sh-nav-item ${sec.id === activeSectionId ? 'is-active' : ''}"
            data-sh-section="${sec.id}" aria-current="${sec.id === activeSectionId ? 'page' : 'false'}">
            <span class="sh-nav-icon">${uiIcon(sec.icon, 16)}</span>
            <span class="sh-nav-label">${escapeHtml(sec.label)}</span>
          </button>
        `).join('')}
      </div>
    `).join('');
  })();

  const mobileTabsHtml = sections.map(sec => `
    <button type="button" class="sh-mobile-tab ${sec.id === activeSectionId ? 'is-active' : ''}"
      data-sh-section="${sec.id}" aria-current="${sec.id === activeSectionId ? 'page' : 'false'}">
      ${uiIcon(sec.icon, 15)}<span>${escapeHtml(sec.label)}</span>
    </button>
  `).join('');

  container.innerHTML = `
    <div class="sh-shell">
      <!-- STICKY FULL-WIDTH TOP BAR -->
      <header class="sh-topbar-shell">
        <div class="sh-topbar">
          <div class="sh-topbar-left">
            <button type="button" id="btn-sh-back-hub" class="api2-back-btn" title="Kembali ke Beranda">
              ${uiIcon('chevronLeft', 15)}<span>Kembali</span>
            </button>
            <span class="api2-vsep" aria-hidden="true"></span>
            <div class="sh-title-wrap">
              <strong class="sh-title">Pengaturan</strong>
              <span class="sh-crumb-sep" aria-hidden="true">/</span>
              <span class="sh-crumb-active" id="sh-crumb-active"></span>
            </div>
          </div>
          <div class="sh-topbar-right">
            <span class="sh-role-chip">${uiIcon('user', 13)}<span>${escapeHtml(roleText)}</span></span>
          </div>
        </div>

        <!-- TAB HORIZONTAL RESPONSIF (TABLET / MOBILE) -->
        <nav class="sh-mobile-tabs" aria-label="Menu Pengaturan">${mobileTabsHtml}</nav>
      </header>

      <div class="sh-body">
        <!-- SIDEBAR KIRI DESKTOP -->
        <aside class="sh-sidebar" aria-label="Navigasi Pengaturan">
          ${groupedNavHtml}
        </aside>

        <!-- AREA KONTEN SCROLLABLE -->
        <main class="sh-content" id="sh-content-scroll">
          <div class="sh-panel-host" id="sh-panel-host"></div>
        </main>
      </div>
    </div>
  `;

  const hostEl = container.querySelector('#sh-panel-host');
  const crumbEl = container.querySelector('#sh-crumb-active');
  const scrollEl = container.querySelector('#sh-content-scroll');

  const mountActiveSection = () => {
    const activeSec = sections.find(s => s.id === activeSectionId) || sections[0];
    if (!activeSec || !hostEl) return;

    if (crumbEl) crumbEl.textContent = activeSec.label;

    container.querySelectorAll('[data-sh-section]').forEach(btn => {
      const isActive = btn.dataset.shSection === activeSec.id;
      btn.classList.toggle('is-active', isActive);
      btn.setAttribute('aria-current', isActive ? 'page' : 'false');
    });

    hostEl.innerHTML = '';
    hostEl.dataset.section = activeSec.id;
    if (scrollEl) scrollEl.scrollTop = 0;

    if (activeSec.id === 'school') {
      renderSchoolProfileView(hostEl);
    } else if (activeSec.id === 'api') {
      renderSettingsView(hostEl, { onNavigateTab, embedded: true });
    } else if (activeSec.id === 'access') {
      renderAccessControlView(hostEl);
    } else if (activeSec.id === 'backup') {
      renderBackupRestorePanel(hostEl);
    } else {
      renderPreferencesPanel(hostEl);
    }

    const activeMobileTab = container.querySelector('.sh-mobile-tab.is-active');
    if (activeMobileTab && typeof activeMobileTab.scrollIntoView === 'function' && window.innerWidth <= 860) {
      try {
        activeMobileTab.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
      } catch {}
    }
  };

  container.querySelector('#btn-sh-back-hub')?.addEventListener('click', () => {
    if (typeof onNavigateTab === 'function') onNavigateTab('hub');
    else document.getElementById('header-btn-hub')?.click();
  });

  container.querySelectorAll('[data-sh-section]').forEach(btn => {
    btn.addEventListener('click', () => {
      const nextId = btn.dataset.shSection;
      if (!nextId || nextId === activeSectionId) return;
      activeSectionId = nextId;
      saveSection(nextId);
      mountActiveSection();
    });
  });

  mountActiveSection();
}
