/**
 * js/ui/studentCasesView.js - Portal Khusus Pencatatan Kasus & Pembinaan Siswa (Terpisah dari Word Pro, Terhubung Penuh)
 * Dirancang clean, flat enterprise, native-mobile responsive, bebas AI slop.
 * Mendukung role Wali Kelas (walas), Kepala Sekolah, TU, & Administrator,
 * integrasi live biodata siswa SIMDIK, pembuatan surat sesuai ketentuan Kepsek/Kesiswaan,
 * serta generator Laporan Bulanan Wali Kelas (.docx / PDF / Excel / Word Pro).
 */

import { store } from '../state.js';
import {
  CASE_CATEGORIES,
  CASE_LETTER_PRESETS,
  CASE_SEVERITY_LEVELS,
  CASE_STATUSES,
  buildCaseFollowUpDocModel,
  buildMonthlyCaseReportCsv,
  buildMonthlyCaseReportDocModel,
  buildPrintableMonthlyCaseHtml,
  computeStudentCaseStats,
  filterAndSortStudentCases,
  getCaseLetterPreset,
  getCaseStatusMeta,
  getSeverityMeta,
  groupCasesByStudent
} from '../letters/studentCases.js';
import { AGENDA_MONTH_LABELS, collectAvailableAgendaYears } from '../letters/agenda.js';
import { resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import { compressImageToTargetBytes, uint8ArrayToBase64 } from '../letters/fileCompressor.js';
import {
  canDeleteStudentCase,
  getRoleLabel,
  isWalasUser
} from '../auth/permissions.js';
import {
  deleteStudentCaseCloud,
  fetchSimdikStudentsCloud,
  saveStudentCaseCloud
} from '../sync/workspaceClient.js';
import { executeAiRequest, getActiveAiConfig } from '../ai/client.js';
import { renderDocx } from '../docx/render.js';
import { downloadFile } from '../utils/download.js';
import { showToast } from './notification.js';
import { uiIcon } from './icons.js';

let casePortalTab = 'cases'; // 'cases' | 'students' | 'report'
let caseSearchQuery = '';
let caseUnitFilter = 'all';
let caseSeverityFilter = 'all';
let caseStatusFilter = 'all';
let caseMonthFilter = 'all';
let caseYearFilter = 'all';
let caseClassFilter = '';
let selectedCaseDetailId = '';
let reportMonthFilter = String(new Date().getMonth() + 1).padStart(2, '0');
let reportYearFilter = String(new Date().getFullYear());
let reportClassFilter = '';
let reportNotesDraft = '';
let cachedSimdikStudents = [];
let isFetchingSimdikStudents = false;

function esc(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatReadableDate(raw = '') {
  if (!raw) return '-';
  const s = String(raw).trim();
  const d = new Date(/^\d{4}-\d{2}-\d{2}$/.test(s) ? `${s}T00:00:00` : s);
  if (Number.isNaN(d.getTime())) return s;
  return d.toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' });
}

function normalizeWaPhone(raw = '') {
  let digits = String(raw || '').replace(/[^0-9]/g, '');
  if (!digits) return '';
  if (digits.startsWith('0')) digits = `62${digits.slice(1)}`;
  else if (digits.startsWith('8')) digits = `62${digits}`;
  return digits.length >= 9 ? digits : '';
}

function printHtmlDocumentSafely(html) {
  const win = typeof window.open === 'function' ? window.open('', '_blank', 'width=1024,height=740') : null;
  if (win && win.document) {
    win.document.open();
    win.document.write(html);
    win.document.close();
    setTimeout(() => {
      try { win.focus(); win.print(); } catch {}
    }, 280);
    return;
  }
  const iframe = document.createElement('iframe');
  iframe.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;';
  iframe.srcdoc = html;
  document.body.appendChild(iframe);
  iframe.onload = () => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } catch {
      showToast('Tidak dapat membuka dialog cetak di browser ini.', 'warning');
    }
    setTimeout(() => { try { iframe.remove(); } catch {} }, 1500);
  };
}

function getEffectiveClassScope(user) {
  if (caseClassFilter) return caseClassFilter;
  if (isWalasUser(user) && user?.assignedClass) return user.assignedClass;
  return '';
}

function openDocInWordPro(docModel, { caseIdForLink = '', onOpenInWordPro, toastText = 'Dokumen dibuka di Word Pro.' } = {}) {
  const state = store.getState();
  const unitId = docModel.targetUnitId || state.activeUnitId || 'smk';
  const targetSchool = resolveSchoolProfileForUnit(unitId, store.getSchoolProfile(), state.kopGallery || []);
  if (caseIdForLink) {
    store.setPendingCaseLetterLink({
      caseId: caseIdForLink,
      title: docModel.meta?.title || 'Surat Kasus Siswa',
      nomorSurat: docModel.meta?.nomorSurat || ''
    });
  } else {
    store.setPendingCaseLetterLink(null);
  }
  store.setState({
    activeVaultId: null,
    activeSmartVaultId: null,
    activeUploadedDocx: null,
    document: docModel,
    smartDocument: {
      pages: [],
      pendingDocModel: docModel,
      targetUnitId: targetSchool.unitId || unitId,
      schoolProfile: targetSchool,
      isBlankDraft: false,
      meta: docModel.meta,
      updatedAt: new Date().toISOString()
    }
  }, true);
  showToast(toastText, 'success');
  onOpenInWordPro?.();
}

export function renderStudentCasesPortal(container, {
  onExitToWord = null,
  onOpenInWordPro = null,
  onLogout = null
} = {}) {
  if (!container) return;

  const state = store.getState();
  const user = state.authUser;
  const isWalas = isWalasUser(user);
  const activeUnit = store.getActiveUnitId?.() || 'smk';
  const allCases = store.getStudentCases();

  if (isWalas && user?.assignedClass && !reportClassFilter) {
    reportClassFilter = user.assignedClass;
  }

  const effectiveClassFilter = getEffectiveClassScope(user);
  const filteredCases = filterAndSortStudentCases(allCases, {
    query: caseSearchQuery,
    unitFilter: caseUnitFilter,
    severity: caseSeverityFilter,
    status: caseStatusFilter,
    classFilter: effectiveClassFilter || 'all',
    month: caseMonthFilter,
    year: caseYearFilter
  });

  const statsAll = computeStudentCaseStats(
    effectiveClassFilter
      ? allCases.filter(c => String(c.studentClass || '').toLowerCase().includes(effectiveClassFilter.toLowerCase()))
      : allCases
  );
  const studentGroups = groupCasesByStudent(filteredCases);
  const availableYears = collectAvailableAgendaYears(allCases, c => c.incidentDate || c.createdAt);

  const reportCases = filterAndSortStudentCases(allCases, {
    unitFilter: caseUnitFilter,
    classFilter: (reportClassFilter || '').trim() || 'all',
    month: reportMonthFilter,
    year: reportYearFilter,
    sortBy: 'oldest'
  });
  const reportStats = computeStudentCaseStats(reportCases);
  const reportMonthIdx = reportMonthFilter !== 'all' ? Number(reportMonthFilter) - 1 : -1;
  const reportPeriodLabel = `${reportMonthIdx >= 0 && reportMonthIdx < 12 ? AGENDA_MONTH_LABELS[reportMonthIdx] : 'Semua Bulan'}${reportYearFilter !== 'all' ? ` ${reportYearFilter}` : ''}`;

  const severityChip = (sev) => {
    const meta = getSeverityMeta(sev);
    const cls = sev === 'berat' ? 'is-berat' : (sev === 'sedang' ? 'is-sedang' : 'is-ringan');
    return `<span class="sc-badge ${cls}">${esc(meta.label)}</span>`;
  };

  const statusChip = (st) => {
    const meta = getCaseStatusMeta(st);
    const cls = st === 'selesai' ? 'is-done' : (st === 'surat_tindak_lanjut' ? 'is-letter' : 'is-open');
    return `<span class="sc-status ${cls}">${esc(meta.label)}</span>`;
  };

  container.innerHTML = `
    <div class="sc-portal-shell" id="sc-portal-shell">
      <!-- HEADER KHUSUS PORTAL KASUS SISWA (TERPISAH DARI RIBBON WORD) -->
      <header class="sc-topbar">
        <div class="sc-topbar-left">
          <div class="sc-brand-mark" aria-hidden="true">${uiIcon('userCheck', 18)}</div>
          <div class="sc-brand-meta">
            <h1>Pencatatan Kasus &amp; Pembinaan Siswa</h1>
            <div class="sc-brand-sub">
              <span>${esc(user?.displayName || user?.username || 'Pengguna')}</span>
              <span class="sc-role-pill">${esc(getRoleLabel(user?.role || 'tu'))}</span>
              ${user?.assignedClass ? `<span class="sc-class-pill">Kelas ${esc(user.assignedClass)}</span>` : ''}
            </div>
          </div>
        </div>

        <div class="sc-topbar-actions">
          <button type="button" id="btn-sc-new-case" class="btn btn-primary btn-sm">
            ${uiIcon('plus', 15)}<span>Catat Kasus Baru</span>
          </button>
          ${!isWalas ? `
            <button type="button" id="btn-sc-switch-word" class="btn btn-secondary btn-sm sc-switch-word-btn" title="Beralih ke ruang kerja Persuratan Word">
              ${uiIcon('fileEdit', 14)}<span>Persuratan Word</span>
            </button>
          ` : `
            <button type="button" id="btn-sc-logout" class="btn btn-secondary btn-sm" title="Keluar akun">
              ${uiIcon('logOut', 14)}<span>Keluar</span>
            </button>
          `}
        </div>
      </header>

      <!-- SUB-NAVIGASI PORTAL KASUS -->
      <nav class="sc-subnav" aria-label="Menu Portal Kasus Siswa">
        <button type="button" class="sc-subnav-btn ${casePortalTab === 'cases' ? 'is-active' : ''}" data-sc-tab="cases">
          ${uiIcon('list', 15)}<span>Kronologi Kasus</span>
          <span class="sc-tab-count">${statsAll.active}</span>
        </button>
        <button type="button" class="sc-subnav-btn ${casePortalTab === 'students' ? 'is-active' : ''}" data-sc-tab="students">
          ${uiIcon('users', 15)}<span>Rekam Jejak Siswa</span>
          <span class="sc-tab-count">${groupCasesByStudent(allCases).length}</span>
        </button>
        <button type="button" class="sc-subnav-btn ${casePortalTab === 'report' ? 'is-active' : ''}" data-sc-tab="report">
          ${uiIcon('fileSpreadsheet', 15)}<span>Laporan Bulanan</span>
        </button>
      </nav>

      <!-- KONTEN UTAMA PORTAL -->
      <main class="sc-main-scroll">
        <div class="sc-content-container">
          <!-- KPI BAR COMPACT -->
          <section class="sc-kpi-row" aria-label="Ringkasan Kasus Siswa">
            <div class="sc-kpi-item">
              <span>Total Catatan</span>
              <strong>${statsAll.total}</strong>
            </div>
            <div class="sc-kpi-item is-amber">
              <span>Dalam Penanganan</span>
              <strong>${statsAll.active}</strong>
            </div>
            <div class="sc-kpi-item is-red">
              <span>Tingkat Berat</span>
              <strong>${statsAll.berat}</strong>
            </div>
            <div class="sc-kpi-item is-green">
              <span>Selesai Dibina</span>
              <strong>${statsAll.selesai}</strong>
            </div>
          </section>

          ${casePortalTab === 'cases' ? `
            <!-- FILTER & SEARCH BAR -->
            <section class="sc-filter-panel">
              <div class="sc-search-input-wrap">
                ${uiIcon('search', 16)}
                <input type="search" id="sc-search-input" class="form-control" value="${esc(caseSearchQuery)}"
                  placeholder="Cari nama siswa, NIS, kelas, kode kasus, atau isi kronologi (toleran typo)...">
              </div>
              <div class="sc-filter-selects">
                <select id="sc-filter-unit" class="form-control" aria-label="Filter Unit">
                  <option value="all" ${caseUnitFilter === 'all' ? 'selected' : ''}>Semua Unit</option>
                  <option value="smk" ${caseUnitFilter === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari</option>
                  <option value="smp" ${caseUnitFilter === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
                </select>
                <select id="sc-filter-severity" class="form-control" aria-label="Filter Tingkat Kasus">
                  <option value="all" ${caseSeverityFilter === 'all' ? 'selected' : ''}>Semua Tingkat</option>
                  <option value="ringan" ${caseSeverityFilter === 'ringan' ? 'selected' : ''}>Ringan</option>
                  <option value="sedang" ${caseSeverityFilter === 'sedang' ? 'selected' : ''}>Sedang</option>
                  <option value="berat" ${caseSeverityFilter === 'berat' ? 'selected' : ''}>Berat</option>
                </select>
                <select id="sc-filter-status" class="form-control" aria-label="Filter Status Kasus">
                  <option value="all" ${caseStatusFilter === 'all' ? 'selected' : ''}>Semua Status</option>
                  ${CASE_STATUSES.map(st => `<option value="${st.id}" ${caseStatusFilter === st.id ? 'selected' : ''}>${esc(st.label)}</option>`).join('')}
                </select>
                <select id="sc-filter-month" class="form-control" aria-label="Filter Bulan">
                  <option value="all" ${caseMonthFilter === 'all' ? 'selected' : ''}>Semua Bulan</option>
                  ${AGENDA_MONTH_LABELS.map((m, idx) => {
                    const mv = String(idx + 1).padStart(2, '0');
                    return `<option value="${mv}" ${caseMonthFilter === mv ? 'selected' : ''}>${esc(m)}</option>`;
                  }).join('')}
                </select>
                <input type="text" id="sc-filter-class" class="form-control" value="${esc(effectiveClassFilter)}"
                  placeholder="Filter kelas (mis. X DKV 1)" aria-label="Filter Kelas">
              </div>
            </section>

            <!-- DAFTAR KARTU KRONOLOGI KASUS -->
            ${filteredCases.length === 0 ? `
              <section class="sc-empty-box">
                <div class="sc-empty-icon">${uiIcon('userCheck', 28)}</div>
                <h3>${allCases.length === 0 ? 'Belum Ada Catatan Kasus Siswa' : 'Tidak Ada Catatan Sesuai Filter'}</h3>
                <p>${allCases.length === 0
                  ? 'Klik "Catat Kasus Baru" untuk mendokumentasikan kronologi pembinaan siswa langsung dengan biodata SIMDIK.'
                  : 'Coba ubah filter pencarian, tingkat kasus, atau periode bulan.'}</p>
                <button type="button" id="btn-sc-empty-add" class="btn btn-primary btn-sm">
                  ${uiIcon('plus', 14)}<span>Catat Kasus Siswa Pertama</span>
                </button>
              </section>
            ` : `
              <section class="sc-cards-grid" aria-label="Daftar Kasus Siswa">
                ${filteredCases.map(c => {
                  const linkedCount = Array.isArray(c.linkedLetters) ? c.linkedLetters.length : 0;
                  return `
                    <article class="sc-case-card" data-case-id="${esc(c.id)}">
                      <div class="sc-case-card-head">
                        <div class="sc-case-badges">
                          ${severityChip(c.severity)}
                          ${statusChip(c.status)}
                          <span class="sc-unit-tag">${c.unitId === 'smp' ? 'SMP' : 'SMK'}</span>
                        </div>
                        <span class="sc-case-date">${esc(c.caseCode || '')} · ${esc(formatReadableDate(c.incidentDate))}</span>
                      </div>

                      <div class="sc-case-student">
                        <strong>${esc(c.studentName)}</strong>
                        <span>${esc(c.studentClass || 'Kelas -')}${c.studentNis ? ` · NIS ${esc(c.studentNis)}` : ''}</span>
                      </div>

                      <div class="sc-case-cat">${esc(c.category || 'Pembinaan')}</div>
                      <p class="sc-case-chrono">${esc(c.chronology || '-')}</p>

                      ${c.leadershipDirective ? `
                        <div class="sc-case-directive">
                          <strong>Arahan ${esc(c.directiveBy || 'Pimpinan')}:</strong> ${esc(c.leadershipDirective)}
                        </div>
                      ` : ''}

                      <div class="sc-case-card-foot">
                        <div class="sc-case-foot-meta">
                          ${linkedCount > 0
                            ? `<span class="sc-letter-link-pill">${uiIcon('fileCheck', 12)} ${linkedCount} Surat Terbit</span>`
                            : `<span>Oleh: ${esc(c.createdByName || c.createdBy || '-')}</span>`}
                        </div>
                        <div class="sc-case-foot-actions">
                          <button type="button" class="btn btn-sm btn-secondary btn-sc-detail" data-id="${esc(c.id)}">Detail</button>
                          <button type="button" class="btn btn-sm btn-primary btn-sc-make-letter" data-id="${esc(c.id)}">
                            ${uiIcon('sendOut', 13)}<span>Buat Surat</span>
                          </button>
                        </div>
                      </div>
                    </article>
                  `;
                }).join('')}
              </section>
            `}
          ` : ''}

          ${casePortalTab === 'students' ? `
            <!-- REKAM JEJAK PER SISWA -->
            <section class="sc-filter-panel">
              <div class="sc-search-input-wrap">
                ${uiIcon('search', 16)}
                <input type="search" id="sc-search-input" class="form-control" value="${esc(caseSearchQuery)}"
                  placeholder="Cari nama siswa atau kelas untuk melihat seluruh riwayat kasusnya...">
              </div>
            </section>

            ${studentGroups.length === 0 ? `
              <section class="sc-empty-box">
                <div class="sc-empty-icon">${uiIcon('users', 28)}</div>
                <h3>Belum Ada Rekam Jejak Siswa</h3>
                <p>Rekam jejak otomatis terbentuk saat catatan kasus atau pembinaan siswa ditambahkan.</p>
              </section>
            ` : `
              <section class="sc-student-list">
                ${studentGroups.map(sg => `
                  <article class="sc-student-card">
                    <div class="sc-student-card-head">
                      <div>
                        <h3>${esc(sg.studentName)}</h3>
                        <p>${esc(sg.studentClass)} · NIS ${esc(sg.studentNis)} · Ortu/Wali: ${esc(sg.parentName)}</p>
                      </div>
                      <div class="sc-student-counts">
                        <span class="sc-badge ${sg.beratCount > 0 ? 'is-berat' : (sg.sedangCount > 0 ? 'is-sedang' : 'is-ringan')}">
                          ${sg.totalCases} Catatan
                        </span>
                        <span class="sc-status ${sg.openCases > 0 ? 'is-open' : 'is-done'}">
                          ${sg.openCases > 0 ? `${sg.openCases} Aktif` : 'Semua Selesai'}
                        </span>
                      </div>
                    </div>
                    <div class="sc-student-timeline">
                      ${sg.cases.slice(0, 4).map(c => `
                        <button type="button" class="sc-mini-case-row btn-sc-detail" data-id="${esc(c.id)}">
                          ${severityChip(c.severity)}
                          <span class="sc-mini-date">${esc(formatReadableDate(c.incidentDate))}</span>
                          <span class="sc-mini-text">${esc(c.category)}: ${esc(c.chronology)}</span>
                          ${uiIcon('chevronRight', 14)}
                        </button>
                      `).join('')}
                    </div>
                  </article>
                `).join('')}
              </section>
            `}
          ` : ''}

          ${casePortalTab === 'report' ? `
            <!-- GENERATOR LAPORAN BULANAN WALI KELAS / KESISWAAN -->
            <section class="sc-report-card">
              <div class="sc-report-head">
                <div>
                  <h3>Laporan Bulanan Pencatatan Kasus &amp; Pembinaan Siswa</h3>
                  <p>Khusus untuk pelaporan rutin Wali Kelas maupun Kesiswaan ke Kepala Sekolah (berkop resmi SMP/SMK IT Al-Hawari).</p>
                </div>
                <span class="sc-badge is-ringan">${reportCases.length} Kasus pada Periode Ini</span>
              </div>

              <div class="sc-report-filters">
                <label class="sc-field">
                  <span>Bulan Laporan</span>
                  <select id="sc-rep-month" class="form-control">
                    <option value="all" ${reportMonthFilter === 'all' ? 'selected' : ''}>Semua Bulan</option>
                    ${AGENDA_MONTH_LABELS.map((m, idx) => {
                      const mv = String(idx + 1).padStart(2, '0');
                      return `<option value="${mv}" ${reportMonthFilter === mv ? 'selected' : ''}>${esc(m)}</option>`;
                    }).join('')}
                  </select>
                </label>
                <label class="sc-field">
                  <span>Tahun</span>
                  <select id="sc-rep-year" class="form-control">
                    <option value="all" ${reportYearFilter === 'all' ? 'selected' : ''}>Semua Tahun</option>
                    ${availableYears.map(yr => `<option value="${esc(yr)}" ${reportYearFilter === yr ? 'selected' : ''}>${esc(yr)}</option>`).join('')}
                  </select>
                </label>
                <label class="sc-field">
                  <span>Lingkup Kelas Binaan</span>
                  <input type="text" id="sc-rep-class" class="form-control" value="${esc(reportClassFilter)}"
                    placeholder="Kosongkan untuk Semua Kelas (mis. X DKV 1)">
                </label>
              </div>

              <label class="sc-field" style="margin-top:10px;">
                <span>Catatan Evaluasi &amp; Rekomendasi Wali Kelas (Masuk ke Laporan)</span>
                <textarea id="sc-rep-notes" class="form-control" rows="3"
                  placeholder="Contoh: Secara umum kondisi kelas kondusif; 2 siswa keterlambatan sudah dibina bersama orang tua...">${esc(reportNotesDraft)}</textarea>
              </label>

              <div class="sc-report-summary-strip">
                <span>Ringan: <strong>${reportStats.ringan}</strong></span>
                <span>Sedang: <strong>${reportStats.sedang}</strong></span>
                <span>Berat: <strong>${reportStats.berat}</strong></span>
                <span>Dalam Pembinaan: <strong>${reportStats.active}</strong></span>
                <span>Selesai: <strong>${reportStats.selesai}</strong></span>
              </div>

              <div class="sc-report-actions">
                <button type="button" id="btn-sc-rep-wordpro" class="btn btn-primary">
                  ${uiIcon('fileEdit', 15)}<span>Buat &amp; Edit di Word Pro</span>
                </button>
                <button type="button" id="btn-sc-rep-docx" class="btn btn-secondary">
                  ${uiIcon('download', 15)}<span>Unduh Word (.docx)</span>
                </button>
                <button type="button" id="btn-sc-rep-pdf" class="btn btn-secondary">
                  ${uiIcon('printer', 15)}<span>Cetak / PDF Laporan</span>
                </button>
                <button type="button" id="btn-sc-rep-csv" class="btn btn-secondary">
                  ${uiIcon('fileSpreadsheet', 15)}<span>Ekspor Excel (.csv)</span>
                </button>
              </div>
            </section>
          ` : ''}
        </div>
      </main>

      <!-- MOBILE BOTTOM NAVIGATION KHUSUS PORTAL KASUS -->
      <nav class="sc-mobile-bottom-nav" aria-label="Navigasi Portal Kasus Mobile">
        <button type="button" class="sc-mnav-item ${casePortalTab === 'cases' ? 'is-active' : ''}" data-sc-tab="cases">
          ${uiIcon('list', 19)}<span>Kasus</span>
        </button>
        <button type="button" class="sc-mnav-item ${casePortalTab === 'students' ? 'is-active' : ''}" data-sc-tab="students">
          ${uiIcon('users', 19)}<span>Siswa</span>
        </button>
        <button type="button" id="btn-sc-mobile-add" class="sc-mnav-item is-primary">
          ${uiIcon('plus', 20)}<span>Catat</span>
        </button>
        <button type="button" class="sc-mnav-item ${casePortalTab === 'report' ? 'is-active' : ''}" data-sc-tab="report">
          ${uiIcon('fileSpreadsheet', 19)}<span>Laporan</span>
        </button>
        ${!isWalas ? `
          <button type="button" id="btn-sc-mobile-word" class="sc-mnav-item">
            ${uiIcon('fileEdit', 19)}<span>Word</span>
          </button>
        ` : `
          <button type="button" id="btn-sc-mobile-logout" class="sc-mnav-item">
            ${uiIcon('logOut', 19)}<span>Keluar</span>
          </button>
        `}
      </nav>
    </div>

    <!-- MODAL TAMBAH / EDIT KASUS SISWA -->
    <div id="modal-sc-form" class="modal-overlay hidden" role="dialog" aria-modal="true" aria-labelledby="modal-sc-form-title">
      <div class="modal-card sc-modal-card">
        <div class="sc-modal-head">
          <h3 id="modal-sc-form-title">Catat Kronologi Kasus Siswa</h3>
          <button type="button" id="btn-sc-close-form" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 15)}</button>
        </div>

        <form id="form-sc-case" class="sc-form-body">
          <input type="hidden" id="sc-f-id" value="">
          <input type="hidden" id="sc-f-student-id" value="">

          <!-- Pencarian Cepat Siswa SIMDIK -->
          <div class="sc-simdik-lookup">
            <div class="sc-simdik-lookup-head">
              <span>Tarik Biodata Siswa dari SIMDIK (Opsional)</span>
              <button type="button" id="btn-sc-load-simdik" class="btn btn-sm btn-secondary">
                ${uiIcon('refresh', 13)}<span>Muat Siswa SIMDIK</span>
              </button>
            </div>
            <input type="search" id="sc-simdik-search" class="form-control" placeholder="Ketik nama / NIS / kelas siswa SIMDIK...">
            <div id="sc-simdik-results" class="sc-simdik-results hidden"></div>
          </div>

          <div class="sc-form-grid-2">
            <label class="sc-field">
              <span>Nama Siswa *</span>
              <input type="text" id="sc-f-name" class="form-control" required placeholder="Nama lengkap siswa">
            </label>
            <label class="sc-field">
              <span>Kelas / Rombel</span>
              <input type="text" id="sc-f-class" class="form-control" placeholder="mis. X DKV 1 / VIII A">
            </label>
          </div>

          <div class="sc-form-grid-3">
            <label class="sc-field">
              <span>Unit Sekolah</span>
              <select id="sc-f-unit" class="form-control">
                <option value="smk" ${activeUnit === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari</option>
                <option value="smp" ${activeUnit === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
              </select>
            </label>
            <label class="sc-field">
              <span>NIS / NISN</span>
              <input type="text" id="sc-f-nis" class="form-control" placeholder="Opsional">
            </label>
            <label class="sc-field">
              <span>Tanggal Kejadian</span>
              <input type="date" id="sc-f-date" class="form-control" value="${new Date().toISOString().slice(0, 10)}">
            </label>
          </div>

          <div class="sc-form-grid-2">
            <label class="sc-field">
              <span>Nama Orang Tua / Wali</span>
              <input type="text" id="sc-f-parent" class="form-control" placeholder="Untuk keperluan surat panggilan">
            </label>
            <label class="sc-field">
              <span>No. HP / WhatsApp Orang Tua</span>
              <input type="tel" id="sc-f-parent-phone" class="form-control" placeholder="08xxxxxxxxxx">
            </label>
          </div>

          <div class="sc-form-grid-2">
            <label class="sc-field">
              <span>Kategori Kasus</span>
              <select id="sc-f-category" class="form-control">
                ${CASE_CATEGORIES.map(cat => `<option value="${esc(cat)}">${esc(cat)}</option>`).join('')}
              </select>
            </label>
            <label class="sc-field">
              <span>Status Penanganan</span>
              <select id="sc-f-status" class="form-control">
                ${CASE_STATUSES.map(st => `<option value="${st.id}">${esc(st.label)}</option>`).join('')}
              </select>
            </label>
          </div>

          <div class="sc-field">
            <span>Tingkat Kasus (Tanpa Sistem Poin) *</span>
            <div class="sc-severity-segment" role="radiogroup" aria-label="Tingkat Kasus">
              ${CASE_SEVERITY_LEVELS.map((sev, idx) => `
                <label class="sc-sev-opt">
                  <input type="radio" name="sc_severity" value="${sev.id}" ${idx === 0 ? 'checked' : ''}>
                  <span><strong>${esc(sev.label)}</strong><small>${esc(sev.desc)}</small></span>
                </label>
              `).join('')}
            </div>
          </div>

          <label class="sc-field">
            <span>Kronologi Kejadian Lengkap *</span>
            <textarea id="sc-f-chronology" class="form-control" rows="4" required
              placeholder="Tuliskan urutan kejadian secara objektif (waktu, tempat, kronologi singkat, pihak yang terlibat)..."></textarea>
          </label>

          <label class="sc-field">
            <span>Tindakan Pembinaan Awal / Rencana Tindak Lanjut</span>
            <textarea id="sc-f-plan" class="form-control" rows="2"
              placeholder="mis. Sudah diberi pembinaan lisan wali kelas dan siswa berjanji memperbaiki kehadiran..."></textarea>
          </label>

          <label class="sc-field">
            <span>Ketentuan / Arahan dari Kepala Sekolah atau Kesiswaan (Opsional)</span>
            <textarea id="sc-f-directive" class="form-control" rows="2"
              placeholder="mis. Orang tua dipanggil menghadap Waka Kesiswaan hari Senin pukul 09.00 WIB atau terbitkan SP-1..."></textarea>
          </label>

          <div class="sc-field">
            <span>Lampiran Foto / Bukti (Opsional, Otomatis Dikompres)</span>
            <input type="file" id="sc-f-attachment" accept="image/*" class="form-control">
            <div id="sc-f-att-preview" class="sc-att-preview"></div>
          </div>

          <div class="sc-modal-foot">
            <button type="button" id="btn-sc-cancel-form" class="btn btn-secondary">Batal</button>
            <button type="submit" id="btn-sc-submit-form" class="btn btn-primary">
              ${uiIcon('save', 15)}<span>Simpan Catatan Kasus</span>
            </button>
          </div>
        </form>
      </div>
    </div>

    <!-- MODAL DETAIL KASUS & LINIMASA -->
    <div id="modal-sc-detail" class="modal-overlay hidden" role="dialog" aria-modal="true">
      <div class="modal-card sc-modal-card" id="modal-sc-detail-body"></div>
    </div>

    <!-- MODAL BUAT SURAT SESUAI KETENTUAN KEPSEK / KESISWAAN -->
    <div id="modal-sc-letter" class="modal-overlay hidden" role="dialog" aria-modal="true" aria-labelledby="modal-sc-letter-title">
      <div class="modal-card sc-modal-card">
        <div class="sc-modal-head">
          <div>
            <h3 id="modal-sc-letter-title">Buat Surat Tindak Lanjut Kasus</h3>
            <small id="sc-l-student-sub" style="color:#64748B;"></small>
          </div>
          <button type="button" id="btn-sc-close-letter" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 15)}</button>
        </div>

        <form id="form-sc-letter" class="sc-form-body">
          <input type="hidden" id="sc-l-case-id" value="">

          <div class="sc-form-grid-2">
            <label class="sc-field">
              <span>Jenis Surat Resmi *</span>
              <select id="sc-l-preset" class="form-control">
                ${CASE_LETTER_PRESETS.map(p => `<option value="${p.id}">${esc(p.label)}</option>`).join('')}
              </select>
            </label>
            <label class="sc-field">
              <span>Ketentuan / Arahan Dari *</span>
              <select id="sc-l-source" class="form-control">
                <option value="Kepala Sekolah">Kepala Sekolah</option>
                <option value="Bidang Kesiswaan">Bidang Kesiswaan / Waka Kesiswaan</option>
                <option value="Kepala Sekolah &amp; Bidang Kesiswaan" selected>Kepala Sekolah &amp; Bidang Kesiswaan</option>
                <option value="Guru BK &amp; Wali Kelas">Guru BK &amp; Wali Kelas</option>
              </select>
            </label>
          </div>

          <label class="sc-field">
            <span>Judul Surat (Dapat Disesuaikan)</span>
            <input type="text" id="sc-l-title" class="form-control" value="SURAT PANGGILAN ORANG TUA / WALI SISWA">
          </label>

          <label class="sc-field">
            <span>Ketentuan Khusus yang Diminta Kepala Sekolah / Kesiswaan *</span>
            <textarea id="sc-l-directive" class="form-control" rows="3" required
              placeholder="Tuliskan ketentuan khusus dari Kepala Sekolah / Kesiswaan (mis. wajib hadir bersama orang tua, membuat surat pernyataan bermeterai Rp10.000, pembinaan selama 5 hari)..."></textarea>
          </label>

          <div class="sc-form-grid-2">
            <label class="sc-field">
              <span>Hari, Tanggal &amp; Jam Menghadap (Bila Panggilan/Mediasi)</span>
              <input type="text" id="sc-l-schedule" class="form-control" placeholder="mis. Senin, 22 Desember 2026 · Pukul 09.00 WIB">
            </label>
            <label class="sc-field">
              <span>Menghadap / Bertemu Dengan</span>
              <input type="text" id="sc-l-meeting-with" class="form-control" value="Kepala Sekolah / Waka Kesiswaan &amp; Wali Kelas">
            </label>
          </div>

          <label class="sc-field">
            <span>Langkah Pembinaan / Sanksi Edukatif</span>
            <input type="text" id="sc-l-sanction" class="form-control" placeholder="mis. Wajib lapor kehadiran pagi ke Wali Kelas selama 2 pekan">
          </label>

          <label class="sc-check-ai-row">
            <input type="checkbox" id="sc-l-use-ai">
            <span>Susun narasi redaksi surat otomatis dengan <strong>AI</strong> sesuai ketentuan di atas (jika API Key aktif)</span>
          </label>

          <div class="sc-modal-foot sc-letter-foot">
            <button type="button" id="btn-sc-cancel-letter" class="btn btn-secondary">Batal</button>
            <button type="button" id="btn-sc-letter-docx" class="btn btn-secondary">
              ${uiIcon('download', 15)}<span>Unduh .docx</span>
            </button>
            <button type="submit" id="btn-sc-letter-wordpro" class="btn btn-primary">
              ${uiIcon('fileEdit', 15)}<span>Buka di Word Pro</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  `;

  const { openCaseFormModal } = bindStudentCasesEvents(container, { onExitToWord, onOpenInWordPro, onLogout });

  if (selectedCaseDetailId) {
    const found = allCases.find(c => c.id === selectedCaseDetailId);
    if (found) {
      openCaseDetailModal(container, found, {
        onOpenEdit: (c) => openCaseFormModal(c),
        onOpenLetterModal: (c) => openCaseLetterModal(container, c, { onOpenInWordPro }),
        onRefreshPortal: () => renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout })
      });
    } else {
      selectedCaseDetailId = '';
    }
  }
}

function bindStudentCasesEvents(container, { onExitToWord, onOpenInWordPro, onLogout }) {
  const user = store.getState().authUser;
  const isWalas = isWalasUser(user);

  // Switcher & navigasi sub-tab
  container.querySelector('#btn-sc-switch-word')?.addEventListener('click', () => onExitToWord?.());
  container.querySelector('#btn-sc-mobile-word')?.addEventListener('click', () => onExitToWord?.());
  container.querySelector('#btn-sc-logout')?.addEventListener('click', () => onLogout?.());
  container.querySelector('#btn-sc-mobile-logout')?.addEventListener('click', () => onLogout?.());

  container.querySelectorAll('[data-sc-tab]').forEach(btn => {
    btn.addEventListener('click', () => {
      casePortalTab = btn.dataset.scTab || 'cases';
      selectedCaseDetailId = '';
      renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
    });
  });

  // Search & Filter controls
  const searchEl = container.querySelector('#sc-search-input');
  searchEl?.addEventListener('input', (e) => {
    caseSearchQuery = e.target.value || '';
    const pos = e.target.selectionStart || caseSearchQuery.length;
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
    const reEl = container.querySelector('#sc-search-input');
    if (reEl) {
      reEl.focus();
      try { reEl.setSelectionRange(pos, pos); } catch {}
    }
  });

  container.querySelector('#sc-filter-unit')?.addEventListener('change', (e) => {
    caseUnitFilter = e.target.value || 'all';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });
  container.querySelector('#sc-filter-severity')?.addEventListener('change', (e) => {
    caseSeverityFilter = e.target.value || 'all';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });
  container.querySelector('#sc-filter-status')?.addEventListener('change', (e) => {
    caseStatusFilter = e.target.value || 'all';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });
  container.querySelector('#sc-filter-month')?.addEventListener('change', (e) => {
    caseMonthFilter = e.target.value || 'all';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });
  container.querySelector('#sc-filter-class')?.addEventListener('change', (e) => {
    caseClassFilter = e.target.value || '';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });

  // Open Form Tambah Kasus
  const formModal = container.querySelector('#modal-sc-form');
  const formEl = container.querySelector('#form-sc-case');
  let draftAttachment = null;

  const openCaseFormModal = (existingCase = null) => {
    if (!formModal || !formEl) return;
    formEl.reset();
    draftAttachment = existingCase?.attachments?.[0] || null;
    container.querySelector('#modal-sc-form-title').textContent = existingCase
      ? `Edit Kasus: ${existingCase.studentName}`
      : 'Catat Kronologi Kasus Siswa';
    container.querySelector('#sc-f-id').value = existingCase?.id || '';
    container.querySelector('#sc-f-student-id').value = existingCase?.studentId || '';
    container.querySelector('#sc-f-name').value = existingCase?.studentName || '';
    container.querySelector('#sc-f-class').value = existingCase?.studentClass || (isWalas ? (user?.assignedClass || '') : '');
    container.querySelector('#sc-f-unit').value = existingCase?.unitId || store.getActiveUnitId?.() || 'smk';
    container.querySelector('#sc-f-nis').value = existingCase?.studentNis || '';
    container.querySelector('#sc-f-date').value = existingCase?.incidentDate || new Date().toISOString().slice(0, 10);
    container.querySelector('#sc-f-parent').value = existingCase?.parentName || '';
    container.querySelector('#sc-f-parent-phone').value = existingCase?.parentPhone || '';
    container.querySelector('#sc-f-category').value = existingCase?.category || CASE_CATEGORIES[0];
    container.querySelector('#sc-f-status').value = existingCase?.status || 'baru';
    container.querySelector('#sc-f-chronology').value = existingCase?.chronology || '';
    container.querySelector('#sc-f-plan').value = existingCase?.handlingPlan || '';
    container.querySelector('#sc-f-directive').value = existingCase?.leadershipDirective || '';
    const sevVal = existingCase?.severity || 'ringan';
    formEl.querySelectorAll('input[name="sc_severity"]').forEach(r => { r.checked = (r.value === sevVal); });
    const attPrev = container.querySelector('#sc-f-att-preview');
    if (attPrev) {
      attPrev.innerHTML = draftAttachment?.dataUrl
        ? `<div class="sc-att-chip"><span>${esc(draftAttachment.name)}</span></div>`
        : '';
    }
    formModal.classList.remove('hidden');
  };

  container.querySelector('#btn-sc-new-case')?.addEventListener('click', () => openCaseFormModal(null));
  container.querySelector('#btn-sc-empty-add')?.addEventListener('click', () => openCaseFormModal(null));
  container.querySelector('#btn-sc-mobile-add')?.addEventListener('click', () => openCaseFormModal(null));
  container.querySelector('#btn-sc-close-form')?.addEventListener('click', () => formModal?.classList.add('hidden'));
  container.querySelector('#btn-sc-cancel-form')?.addEventListener('click', () => formModal?.classList.add('hidden'));

  // SIMDIK Student Lookup inside form
  const simdikSearchEl = container.querySelector('#sc-simdik-search');
  const simdikResultsEl = container.querySelector('#sc-simdik-results');

  const renderSimdikSuggestions = (query = '') => {
    if (!simdikResultsEl) return;
    const q = String(query || '').trim().toLowerCase();
    if (cachedSimdikStudents.length === 0) {
      simdikResultsEl.classList.add('hidden');
      return;
    }
    const matches = (q
      ? cachedSimdikStudents.filter(s =>
          `${s.name} ${s.nis} ${s.nisn} ${s.className} ${s.kelasJurusan}`.toLowerCase().includes(q)
        )
      : cachedSimdikStudents
    ).slice(0, 8);

    if (matches.length === 0) {
      simdikResultsEl.innerHTML = '<div class="sc-simdik-empty">Tidak ditemukan siswa SIMDIK cocok — Anda dapat mengetik manual di bawah.</div>';
      simdikResultsEl.classList.remove('hidden');
      return;
    }

    simdikResultsEl.innerHTML = matches.map(s => `
      <button type="button" class="sc-simdik-pick-row" data-sid="${esc(s.id)}">
        <strong>${esc(s.name)}</strong>
        <small>${esc(s.className || s.kelasJurusan || '-')} · NIS ${esc(s.nis || '-')} · Ortu: ${esc(s.parentName || '-')}</small>
      </button>
    `).join('');
    simdikResultsEl.classList.remove('hidden');

    simdikResultsEl.querySelectorAll('.sc-simdik-pick-row').forEach(btn => {
      btn.addEventListener('click', () => {
        const picked = cachedSimdikStudents.find(x => String(x.id) === String(btn.dataset.sid));
        if (!picked) return;
        container.querySelector('#sc-f-student-id').value = picked.id || '';
        container.querySelector('#sc-f-name').value = picked.name || '';
        container.querySelector('#sc-f-class').value = picked.className || picked.kelasJurusan || '';
        container.querySelector('#sc-f-unit').value = picked.unitId === 'smp' ? 'smp' : 'smk';
        container.querySelector('#sc-f-nis').value = [picked.nis, picked.nisn].filter(Boolean).join(' / ');
        container.querySelector('#sc-f-parent').value = picked.parentName || '';
        container.querySelector('#sc-f-parent-phone').value = picked.parentPhone || picked.phone || '';
        formEl.dataset.pickedHomeroom = picked.homeroomTeacher || '';
        formEl.dataset.pickedAddress = picked.address || '';
        simdikResultsEl.classList.add('hidden');
        showToast(`Biodata ${picked.name} diisi otomatis dari SIMDIK.`, 'success');
      });
    });
  };

  container.querySelector('#btn-sc-load-simdik')?.addEventListener('click', async (e) => {
    if (isFetchingSimdikStudents) return;
    const btn = e.currentTarget;
    isFetchingSimdikStudents = true;
    btn.disabled = true;
    try {
      const res = await fetchSimdikStudentsCloud({ limit: 500, activeOnly: true });
      if (res?.ok && Array.isArray(res.students)) {
        cachedSimdikStudents = res.students;
        renderSimdikSuggestions(simdikSearchEl?.value || '');
        showToast(`${cachedSimdikStudents.length} siswa aktif SIMDIK siap dipilih.`, 'success');
      } else {
        showToast(res?.error || 'Data SIMDIK belum terhubung — silakan isi biodata manual.', 'warning');
      }
    } finally {
      isFetchingSimdikStudents = false;
      if (document.body.contains(btn)) btn.disabled = false;
    }
  });

  simdikSearchEl?.addEventListener('input', (e) => renderSimdikSuggestions(e.target.value));

  // Kompresi lampiran gambar bukti
  container.querySelector('#sc-f-attachment')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const comp = await compressImageToTargetBytes(file, {
        fileName: file.name,
        targetBytes: 180 * 1024,
        maxSideStart: 1200,
        forceCompress: true
      });
      const mime = comp.mimeType || 'image/jpeg';
      const dataUrl = comp.bytes?.length
        ? `data:${mime};base64,${uint8ArrayToBase64(comp.bytes)}`
        : (comp.thumbDataUrl || '');
      draftAttachment = {
        id: `att-${Date.now()}`,
        name: comp.fileName || file.name,
        mimeType: mime,
        sizeBytes: comp.compressedSizeBytes || comp.bytes?.length || file.size,
        dataUrl,
        addedAt: new Date().toISOString()
      };
      const prev = container.querySelector('#sc-f-att-preview');
      if (prev) prev.innerHTML = `<div class="sc-att-chip"><span>${esc(file.name)} (${Math.round((draftAttachment.sizeBytes || 0) / 1024)} KB)</span></div>`;
    } catch {
      showToast('Gagal memproses gambar lampiran.', 'warning');
    }
  });

  // Simpan Kasus Baru / Edit
  formEl?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const submitBtn = container.querySelector('#btn-sc-submit-form');
    if (submitBtn) submitBtn.disabled = true;
    try {
      const editId = container.querySelector('#sc-f-id')?.value?.trim() || '';
      const existing = editId ? store.getStudentCases().find(c => c.id === editId) : null;
      const selectedSev = formEl.querySelector('input[name="sc_severity"]:checked')?.value || 'ringan';
      const nowIso = new Date().toISOString();
      const baseLogs = Array.isArray(existing?.logs) ? [...existing.logs] : [];
      baseLogs.unshift({
        id: `log-${Date.now()}`,
        at: nowIso,
        actorName: user?.displayName || user?.username || 'Petugas',
        actorRole: user?.role || 'tu',
        type: existing ? 'edit' : 'dibuat',
        note: existing ? 'Memperbarui kronologi / ketentuan kasus.' : 'Catatan kasus awal dilaporkan.',
        statusAfter: container.querySelector('#sc-f-status')?.value || 'baru'
      });

      const payloadCase = {
        ...(existing || {}),
        id: editId || undefined,
        unitId: container.querySelector('#sc-f-unit')?.value || store.getActiveUnitId?.() || 'smk',
        studentId: container.querySelector('#sc-f-student-id')?.value?.trim() || existing?.studentId || '',
        studentName: container.querySelector('#sc-f-name')?.value?.trim() || '',
        studentClass: container.querySelector('#sc-f-class')?.value?.trim() || '',
        studentNis: container.querySelector('#sc-f-nis')?.value?.trim() || '',
        homeroomTeacher: formEl.dataset.pickedHomeroom || existing?.homeroomTeacher || (isWalas ? (user?.displayName || '') : ''),
        studentAddress: formEl.dataset.pickedAddress || existing?.studentAddress || '',
        parentName: container.querySelector('#sc-f-parent')?.value?.trim() || '',
        parentPhone: container.querySelector('#sc-f-parent-phone')?.value?.trim() || '',
        incidentDate: container.querySelector('#sc-f-date')?.value || nowIso.slice(0, 10),
        category: container.querySelector('#sc-f-category')?.value || CASE_CATEGORIES[0],
        severity: selectedSev,
        status: container.querySelector('#sc-f-status')?.value || 'baru',
        chronology: container.querySelector('#sc-f-chronology')?.value?.trim() || '',
        handlingPlan: container.querySelector('#sc-f-plan')?.value?.trim() || '',
        leadershipDirective: container.querySelector('#sc-f-directive')?.value?.trim() || '',
        attachments: draftAttachment ? [draftAttachment] : (existing?.attachments || []),
        logs: baseLogs
      };

      const res = await saveStudentCaseCloud(payloadCase, { unitId: payloadCase.unitId });
      if (res?.ok && res.item) {
        if (Array.isArray(res.studentCases)) store.setStudentCasesList(res.studentCases);
        else store.upsertStudentCaseLocal(res.item);
        showToast('Catatan kasus siswa tersimpan aman ke Cloud.', 'success');
      } else {
        // Fallback offline/local bila server belum login penuh
        const localItem = {
          ...payloadCase,
          id: payloadCase.id || `case-${Date.now()}`,
          caseCode: payloadCase.caseCode || `KS-${String(store.getStudentCases().length + 1).padStart(3, '0')}/${new Date().getFullYear()}`,
          updatedAt: nowIso
        };
        store.upsertStudentCaseLocal(localItem);
        showToast(res?.error ? `Tersimpan lokal (${res.error})` : 'Catatan kasus tersimpan di perangkat.', 'warning');
      }

      formModal?.classList.add('hidden');
      renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
    } finally {
      if (submitBtn && document.body.contains(submitBtn)) submitBtn.disabled = false;
    }
  });

  // Tombol Detail & Buat Surat pada kartu
  container.querySelectorAll('.btn-sc-detail').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = store.getStudentCases().find(c => c.id === btn.dataset.id);
      if (item) {
        selectedCaseDetailId = item.id;
        openCaseDetailModal(container, item, {
          onOpenEdit: (c) => openCaseFormModal(c),
          onOpenLetterModal: (c) => openCaseLetterModal(container, c, { onOpenInWordPro }),
          onRefreshPortal: () => renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout })
        });
      }
    });
  });

  container.querySelectorAll('.btn-sc-make-letter').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = store.getStudentCases().find(c => c.id === btn.dataset.id);
      if (item) openCaseLetterModal(container, item, { onOpenInWordPro });
    });
  });

  // Bind Laporan Bulanan Wali Kelas
  container.querySelector('#sc-rep-month')?.addEventListener('change', (e) => {
    reportMonthFilter = e.target.value || 'all';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });
  container.querySelector('#sc-rep-year')?.addEventListener('change', (e) => {
    reportYearFilter = e.target.value || 'all';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });
  container.querySelector('#sc-rep-class')?.addEventListener('change', (e) => {
    reportClassFilter = e.target.value || '';
    renderStudentCasesPortal(container, { onExitToWord, onOpenInWordPro, onLogout });
  });
  container.querySelector('#sc-rep-notes')?.addEventListener('input', (e) => {
    reportNotesDraft = e.target.value || '';
  });

  const buildReportModel = () => {
    const state = store.getState();
    const cases = filterAndSortStudentCases(store.getStudentCases(), {
      unitFilter: caseUnitFilter,
      classFilter: (reportClassFilter || '').trim() || 'all',
      month: reportMonthFilter,
      year: reportYearFilter,
      sortBy: 'oldest'
    });
    const targetUnit = caseUnitFilter === 'smp' || caseUnitFilter === 'smk' ? caseUnitFilter : (user?.unitId === 'smp' ? 'smp' : 'smk');
    const school = resolveSchoolProfileForUnit(targetUnit, store.getSchoolProfile(), state.kopGallery || []);
    return {
      cases,
      school,
      docModel: buildMonthlyCaseReportDocModel(cases, {
        schoolProfile: school,
        month: reportMonthFilter,
        year: reportYearFilter,
        classLabel: reportClassFilter || 'Semua Kelas',
        reporterName: user?.displayName || user?.username || 'Wali Kelas',
        reporterTitle: getRoleLabel(user?.role || 'walas'),
        reporterNip: user?.nip || '-',
        notes: reportNotesDraft
      })
    };
  };

  container.querySelector('#btn-sc-rep-wordpro')?.addEventListener('click', () => {
    const { docModel } = buildReportModel();
    openDocInWordPro(docModel, {
      onOpenInWordPro,
      toastText: 'Laporan Bulanan Kasus Siswa siap diedit di Word Pro.'
    });
  });

  container.querySelector('#btn-sc-rep-docx')?.addEventListener('click', async (e) => {
    const btn = e.currentTarget;
    btn.disabled = true;
    try {
      const { docModel } = buildReportModel();
      const blob = await renderDocx(docModel, 'blob');
      downloadFile(blob, `Laporan_Bulanan_Kasus_Siswa_${reportYearFilter}.docx`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      showToast('File Word Laporan Bulanan berhasil diunduh.', 'success');
    } catch (err) {
      showToast(`Gagal membuat .docx: ${err?.message || 'error'}`, 'error');
    } finally {
      if (document.body.contains(btn)) btn.disabled = false;
    }
  });

  container.querySelector('#btn-sc-rep-pdf')?.addEventListener('click', () => {
    const { cases, school } = buildReportModel();
    const html = buildPrintableMonthlyCaseHtml(cases, {
      schoolProfile: school,
      classLabel: reportClassFilter || 'Semua Kelas',
      reporterName: user?.displayName || user?.username || 'Wali Kelas',
      notes: reportNotesDraft
    });
    printHtmlDocumentSafely(html);
  });

  container.querySelector('#btn-sc-rep-csv')?.addEventListener('click', () => {
    const { cases, school } = buildReportModel();
    const csv = buildMonthlyCaseReportCsv(cases, {
      schoolName: school.schoolName,
      classLabel: reportClassFilter || 'Semua Kelas'
    });
    downloadFile(csv, `Laporan_Kasus_Siswa_${reportYearFilter}.csv`, 'text/csv;charset=utf-8');
    showToast('File Excel (.csv) Laporan Kasus berhasil diunduh.', 'success');
  });

  return { openCaseFormModal };
}

function openCaseDetailModal(container, caseItem, { onOpenEdit, onOpenLetterModal, onRefreshPortal } = {}) {
  const modal = container.querySelector('#modal-sc-detail');
  const body = container.querySelector('#modal-sc-detail-body');
  if (!modal || !body) return;

  const user = store.getState().authUser;
  const sev = getSeverityMeta(caseItem.severity);
  const st = getCaseStatusMeta(caseItem.status);
  const waDigits = normalizeWaPhone(caseItem.parentPhone);
  const waMessage = encodeURIComponent(
    `Assalamu'alaikum Bapak/Ibu ${caseItem.parentName || 'Wali Murid'}, kami dari ${caseItem.unitId === 'smp' ? 'SMP IT Al-Hawari' : 'SMK IT Al-Hawari'} ingin berkoordinasi terkait pembinaan ananda ${caseItem.studentName} (${caseItem.studentClass || '-'}).`
  );
  const logs = Array.isArray(caseItem.logs) ? caseItem.logs : [];
  const linkedLetters = Array.isArray(caseItem.linkedLetters) ? caseItem.linkedLetters : [];
  const attachments = Array.isArray(caseItem.attachments) ? caseItem.attachments : [];

  body.innerHTML = `
    <div class="sc-modal-head">
      <div>
        <div class="sc-case-badges" style="margin-bottom:4px;">
          <span class="sc-badge ${caseItem.severity === 'berat' ? 'is-berat' : (caseItem.severity === 'sedang' ? 'is-sedang' : 'is-ringan')}">${esc(sev.label)}</span>
          <span class="sc-status ${caseItem.status === 'selesai' ? 'is-done' : 'is-open'}">${esc(st.label)}</span>
          <span class="sc-unit-tag">${caseItem.unitId === 'smp' ? 'SMP' : 'SMK'}</span>
        </div>
        <h3>${esc(caseItem.studentName)} <small style="font-weight:500;color:#64748B;">(${esc(caseItem.caseCode || '-')})</small></h3>
      </div>
      <button type="button" id="btn-sc-close-detail" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 15)}</button>
    </div>

    <div class="sc-detail-scroll">
      <div class="sc-detail-meta-grid">
        <div><small>Kelas / NIS</small><strong>${esc(caseItem.studentClass || '-')} · ${esc(caseItem.studentNis || '-')}</strong></div>
        <div><small>Tanggal &amp; Kategori</small><strong>${esc(formatReadableDate(caseItem.incidentDate))} · ${esc(caseItem.category || '-')}</strong></div>
        <div><small>Orang Tua / Wali</small><strong>${esc(caseItem.parentName || '-')} ${caseItem.parentPhone ? `(${esc(caseItem.parentPhone)})` : ''}</strong></div>
        <div><small>Wali Kelas / Pelapor</small><strong>${esc(caseItem.homeroomTeacher || caseItem.createdByName || '-')}</strong></div>
      </div>

      <div class="sc-detail-section">
        <h4>Kronologi Kasus</h4>
        <p>${esc(caseItem.chronology || '-').replace(/\n/g, '<br>')}</p>
      </div>

      ${caseItem.handlingPlan ? `
        <div class="sc-detail-section">
          <h4>Langkah Pembinaan</h4>
          <p>${esc(caseItem.handlingPlan).replace(/\n/g, '<br>')}</p>
        </div>
      ` : ''}

      ${caseItem.leadershipDirective ? `
        <div class="sc-detail-section is-highlight">
          <h4>Ketentuan Kepala Sekolah / Kesiswaan</h4>
          <p>${esc(caseItem.leadershipDirective).replace(/\n/g, '<br>')}</p>
        </div>
      ` : ''}

      ${attachments.length > 0 ? `
        <div class="sc-detail-section">
          <h4>Lampiran Bukti</h4>
          <div class="sc-detail-atts">
            ${attachments.map(a => a.dataUrl ? `<img src="${esc(a.dataUrl)}" alt="${esc(a.name)}" class="sc-att-img">` : `<span>${esc(a.name)}</span>`).join('')}
          </div>
        </div>
      ` : ''}

      ${linkedLetters.length > 0 ? `
        <div class="sc-detail-section">
          <h4>Surat Resmi Terkait</h4>
          <div class="sc-linked-letters">
            ${linkedLetters.map(l => `
              <div class="sc-linked-letter-item">
                ${uiIcon('fileCheck', 14)}
                <div>
                  <strong>${esc(l.title || 'Surat Kasus')}</strong>
                  <small>Nomor: ${esc(l.nomorSurat || '-')} · ${esc(formatReadableDate(l.createdAt))}</small>
                </div>
              </div>
            `).join('')}
          </div>
        </div>
      ` : ''}

      <!-- Tambah Log Tindak Lanjut -->
      <form id="form-sc-add-log" class="sc-detail-section">
        <h4>Tambah Catatan Perkembangan &amp; Update Status</h4>
        <div class="sc-form-grid-2" style="margin-bottom:8px;">
          <select id="sc-log-status" class="form-control">
            ${CASE_STATUSES.map(s => `<option value="${s.id}" ${caseItem.status === s.id ? 'selected' : ''}>${esc(s.label)}</option>`).join('')}
          </select>
          <button type="submit" class="btn btn-sm btn-secondary">${uiIcon('plus', 13)}<span>Simpan Perkembangan</span></button>
        </div>
        <textarea id="sc-log-note" class="form-control" rows="2" required placeholder="Catat hasil konseling, kehadiran orang tua, atau perkembangan sikap siswa..."></textarea>
      </form>

      ${logs.length > 0 ? `
        <div class="sc-detail-section">
          <h4>Linimasa Penanganan (${logs.length})</h4>
          <div class="sc-timeline">
            ${logs.map(l => `
              <div class="sc-tl-row">
                <div class="sc-tl-dot"></div>
                <div>
                  <strong>${esc(l.actorName || 'Petugas')}</strong> <small>· ${esc(formatReadableDate(l.at))}</small>
                  <p>${esc(l.note || '-')}</p>
                </div>
              </div>
            `).join('')}
          </div>
        </div>
      ` : ''}
    </div>

    <div class="sc-modal-foot sc-detail-foot">
      ${canDeleteStudentCase(user, caseItem) ? `
        <button type="button" id="btn-sc-delete-case" class="btn btn-sm btn-danger">${uiIcon('trash', 14)}<span>Hapus</span></button>
      ` : ''}
      ${waDigits ? `
        <a href="https://wa.me/${waDigits}?text=${waMessage}" target="_blank" rel="noopener" class="btn btn-sm btn-secondary">
          <span>Hubungi Ortu (WA)</span>
        </a>
      ` : ''}
      <button type="button" id="btn-sc-edit-case" class="btn btn-sm btn-secondary">${uiIcon('edit', 14)}<span>Edit</span></button>
      <button type="button" id="btn-sc-detail-letter" class="btn btn-sm btn-primary">${uiIcon('sendOut', 14)}<span>Buat Surat Ketentuan Kepsek/Kesiswaan</span></button>
    </div>
  `;

  modal.classList.remove('hidden');

  const closeDetail = () => {
    selectedCaseDetailId = '';
    modal.classList.add('hidden');
  };
  body.querySelector('#btn-sc-close-detail')?.addEventListener('click', closeDetail);

  body.querySelector('#btn-sc-edit-case')?.addEventListener('click', () => {
    closeDetail();
    onOpenEdit?.(caseItem);
  });

  body.querySelector('#btn-sc-detail-letter')?.addEventListener('click', () => {
    closeDetail();
    onOpenLetterModal?.(caseItem);
  });

  body.querySelector('#btn-sc-delete-case')?.addEventListener('click', async () => {
    if (!confirm(`Hapus catatan kasus ${caseItem.studentName} (${caseItem.caseCode})?`)) return;
    const res = await deleteStudentCaseCloud(caseItem.id, { unitId: caseItem.unitId });
    if (res?.ok && Array.isArray(res.studentCases)) {
      store.setStudentCasesList(res.studentCases);
    } else {
      store.removeStudentCaseLocal(caseItem.id);
    }
    showToast('Catatan kasus siswa dihapus.', 'info');
    closeDetail();
    onRefreshPortal?.();
  });

  body.querySelector('#form-sc-add-log')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const note = body.querySelector('#sc-log-note')?.value?.trim() || '';
    const nextStatus = body.querySelector('#sc-log-status')?.value || caseItem.status;
    if (!note) return;
    const nowIso = new Date().toISOString();
    const nextLogs = [
      {
        id: `log-${Date.now()}`,
        at: nowIso,
        actorName: user?.displayName || user?.username || 'Petugas',
        actorRole: user?.role || 'tu',
        type: 'perkembangan',
        note,
        statusAfter: nextStatus
      },
      ...logs
    ];
    const updated = { ...caseItem, status: nextStatus, logs: nextLogs, updatedAt: nowIso };
    const res = await saveStudentCaseCloud(updated, { unitId: updated.unitId });
    if (res?.ok && res.item) {
      if (Array.isArray(res.studentCases)) store.setStudentCasesList(res.studentCases);
      else store.upsertStudentCaseLocal(res.item);
      openCaseDetailModal(container, res.item, { onOpenEdit, onOpenLetterModal, onRefreshPortal });
    } else {
      store.upsertStudentCaseLocal(updated);
      openCaseDetailModal(container, updated, { onOpenEdit, onOpenLetterModal, onRefreshPortal });
    }
    showToast('Perkembangan kasus dicatat.', 'success');
  });
}

function openCaseLetterModal(container, caseItem, { onOpenInWordPro } = {}) {
  const modal = container.querySelector('#modal-sc-letter');
  const form = container.querySelector('#form-sc-letter');
  if (!modal || !form) return;

  const presetEl = container.querySelector('#sc-l-preset');
  const titleEl = container.querySelector('#sc-l-title');
  const directiveEl = container.querySelector('#sc-l-directive');
  const sourceEl = container.querySelector('#sc-l-source');
  const scheduleEl = container.querySelector('#sc-l-schedule');
  const meetingWithEl = container.querySelector('#sc-l-meeting-with');
  const sanctionEl = container.querySelector('#sc-l-sanction');
  const useAiEl = container.querySelector('#sc-l-use-ai');

  container.querySelector('#sc-l-case-id').value = caseItem.id;
  container.querySelector('#sc-l-student-sub').textContent = `${caseItem.studentName} · ${caseItem.studentClass || '-'} (${caseItem.caseCode || '-'})`;
  presetEl.value = caseItem.severity === 'berat' ? 'SP1' : 'PGL';
  titleEl.value = getCaseLetterPreset(presetEl.value).docTitle;
  directiveEl.value = caseItem.leadershipDirective || '';
  sanctionEl.value = caseItem.handlingPlan || '';

  presetEl.onchange = () => {
    const p = getCaseLetterPreset(presetEl.value);
    titleEl.value = p.docTitle;
  };

  modal.classList.remove('hidden');

  const closeModal = () => modal.classList.add('hidden');
  container.querySelector('#btn-sc-close-letter').onclick = closeModal;
  container.querySelector('#btn-sc-cancel-letter').onclick = closeModal;

  const generateDocModel = async () => {
    const state = store.getState();
    const unitId = caseItem.unitId === 'smp' ? 'smp' : 'smk';
    const targetSchool = resolveSchoolProfileForUnit(unitId, store.getSchoolProfile(), state.kopGallery || []);
    const preset = getCaseLetterPreset(presetEl.value);
    const nextNoInfo = store.getNextFormattedOutgoingNomor?.({
      forcedTypeCode: preset.typeCode,
      title: titleEl.value,
      perihal: preset.defaultPerihal,
      schoolProfile: targetSchool
    });

    const directiveText = directiveEl.value.trim();
    const directiveSource = sourceEl.value || 'Kepala Sekolah & Bidang Kesiswaan';

    // Simpan ketentuan pimpinan terbaru ke catatan kasus
    const updatedCase = {
      ...caseItem,
      leadershipDirective: directiveText || caseItem.leadershipDirective,
      directiveBy: directiveSource
    };
    store.upsertStudentCaseLocal(updatedCase);
    void saveStudentCaseCloud(updatedCase, { unitId });

    let customAiParagraphs = [];
    if (useAiEl?.checked) {
      const aiCfg = getActiveAiConfig();
      if (aiCfg?.apiKey || aiCfg?.useProxy) {
        try {
          const prompt = [
            `Susun 2 hingga 3 paragraf isi surat resmi bahasa Indonesia untuk ${titleEl.value} (${targetSchool.schoolName}) mengenai siswa ${caseItem.studentName} kelas ${caseItem.studentClass || '-'}.`,
            `Kronologi singkat: ${caseItem.chronology}.`,
            `Ketentuan resmi yang diminta ${directiveSource}: ${directiveText}.`,
            sanctionEl.value ? `Langkah pembinaan: ${sanctionEl.value}.` : '',
            scheduleEl.value ? `Jadwal menghadap: ${scheduleEl.value} bertemu ${meetingWithEl.value}.` : '',
            `Tuliskan langsung paragraf isi surat yang sopan, tegas, mendidik, dan baku (tanpa kop, tanpa nomor surat, tanpa tanda tangan karena sudah ada blok otomatis).`
          ].filter(Boolean).join('\n');
          const text = await executeAiRequest({
            config: aiCfg,
            prompt,
            systemPrompt: 'Anda penyusun surat resmi tata usaha & kesiswaan sekolah Indonesia.',
            maxOutputTokens: 1024
          });
          customAiParagraphs = String(text || '').split(/\n{2,}/).map(s => s.trim()).filter(Boolean);
        } catch {
          showToast('AI sedang tidak tersedia — menggunakan template resmi otomatis.', 'info');
        }
      } else {
        showToast('Kunci API AI belum diatur — menggunakan template resmi otomatis.', 'info');
      }
    }

    return buildCaseFollowUpDocModel(updatedCase, {
      schoolProfile: targetSchool,
      presetId: preset.id,
      nomorSurat: nextNoInfo?.nomorSurat || '',
      sequenceNumber: nextNoInfo?.sequenceNumber || 1,
      directiveSource,
      directiveText,
      meetingSchedule: scheduleEl.value.trim(),
      meetingWith: meetingWithEl.value.trim(),
      sanctionOrProvision: sanctionEl.value.trim(),
      customTitle: titleEl.value.trim(),
      customAiParagraphs
    });
  };

  container.querySelector('#btn-sc-letter-docx').onclick = async (e) => {
    const btn = e.currentTarget;
    if (!directiveEl.value.trim()) {
      directiveEl.focus();
      showToast('Isi terlebih dahulu ketentuan yang diminta Kepala Sekolah / Kesiswaan.', 'warning');
      return;
    }
    btn.disabled = true;
    try {
      const docModel = await generateDocModel();
      const blob = await renderDocx(docModel, 'blob');
      downloadFile(blob, `${docModel.meta?.title || 'Surat_Kasus_Siswa'}.docx`.replace(/\s+/g, '_'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      closeModal();
      showToast('Surat tindak lanjut (.docx) berhasil diunduh.', 'success');
    } catch (err) {
      showToast(`Gagal mengunduh .docx: ${err?.message || 'error'}`, 'error');
    } finally {
      if (document.body.contains(btn)) btn.disabled = false;
    }
  };

  form.onsubmit = async (e) => {
    e.preventDefault();
    const btn = container.querySelector('#btn-sc-letter-wordpro');
    if (btn) btn.disabled = true;
    try {
      const docModel = await generateDocModel();
      closeModal();
      openDocInWordPro(docModel, {
        caseIdForLink: caseItem.id,
        onOpenInWordPro,
        toastText: 'Surat tindak lanjut siap diedit & disahkan QR di Word Pro.'
      });
    } finally {
      if (btn && document.body.contains(btn)) btn.disabled = false;
    }
  };
}
