/**
 * js/ui/analyticsView.js - Dashboard Statistik, Analitik & Laporan Rekapitulasi Otomatis
 * Menyajikan KPI persuratan, grafik tren 12 bulan (SVG interaktif), SLA ACC Kepala Sekolah,
 * distribusi kode/unit surat, pemantauan antrean tertunda, serta generator laporan otomatis
 * ke Word Pro, .docx, PDF/Cetak, dan Excel (.csv).
 */

import { store } from '../state.js';
import {
  computeCorrespondenceAnalytics,
  buildRecapReportDocModel,
  buildRecapSpreadsheetCsv,
  buildPrintableRecapHtml
} from '../letters/analytics.js';
import { getActiveAiConfig, executeAiRequest } from '../ai/client.js';
import { renderDocx } from '../docx/render.js';
import { downloadFile } from '../utils/download.js';
import { isCanvasLockedForUser } from '../auth/permissions.js';
import { resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import { AGENDA_MONTH_LABELS } from '../letters/agenda.js';
import { showToast } from './notification.js';
import { uiIcon } from './icons.js';

let analyticsMonthFilter = 'all';
let analyticsYearFilter = 'all';
let analyticsUnitFilter = 'all';
let customReportTitle = 'LAPORAN REKAPITULASI ADMINISTRASI PERSURATAN';
let includeOutgoingInReport = true;
let includeIncomingInReport = true;
let aiNarrativeDraft = '';
let isGeneratingAiNarrative = false;
let chartHoveredIndex = -1;
let isReportOptionsOpen = false;
let isHeaderExportMenuOpen = false;

function escHtml(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getUnitLabel(unitFilter) {
  if (unitFilter === 'smp') return 'SMP IT Al-Hawari';
  if (unitFilter === 'smk') return 'SMK IT Al-Hawari';
  return 'SMP & SMK IT Al-Hawari';
}

function resolveReportSchoolProfile(state, unitFilter) {
  const activeProfile = store.getSchoolProfile();
  if (unitFilter === 'smp' || unitFilter === 'smk') {
    return resolveSchoolProfileForUnit(unitFilter, activeProfile, state.kopGallery || []);
  }
  return activeProfile;
}

/**
 * Merender grafik batang ganda 12 bulan (Surat Keluar vs Surat Masuk) berbasis SVG murni.
 */
function buildMonthlyBarChartSvg(analytics) {
  const series = analytics.monthlySeries || [];
  const maxVal = Math.max(1, analytics.maxMonthlyValue || 1);
  const activeMonth = analytics.filters?.month || 'all';

  const svgWidth = 760;
  const svgHeight = 236;
  const padLeft = 34;
  const padRight = 14;
  const padTop = 18;
  const padBottom = 34;
  const plotW = svgWidth - padLeft - padRight;
  const plotH = svgHeight - padTop - padBottom;
  const step = plotW / 12;
  const hasAnyIncoming = series.some(m => m.incoming > 0);
  const barW = hasAnyIncoming ? Math.max(11, Math.min(18, step * 0.28)) : Math.max(12, Math.min(20, step * 0.34));
  const barGap = 4;

  const yTicks = [0, Math.ceil(maxVal / 2), maxVal];
  const uniqueTicks = [...new Set(yTicks)];

  const gridLines = uniqueTicks.map((val) => {
    const ratio = val / maxVal;
    const y = padTop + plotH - ratio * plotH;
    return `
      <g>
        <line x1="${padLeft}" y1="${y.toFixed(1)}" x2="${svgWidth - padRight}" y2="${y.toFixed(1)}"
          stroke="${val === 0 ? '#E2E8F0' : '#EEF2F6'}" stroke-width="1" />
        <text x="${padLeft - 8}" y="${(y + 3.5).toFixed(1)}" text-anchor="end"
          font-size="11" fill="#64748B" font-family="IBM Plex Sans, system-ui, sans-serif">${val}</text>
      </g>
    `;
  }).join('');

  const bars = series.map((m, idx) => {
    const cx = padLeft + idx * step + step / 2;
    const hOut = m.outgoing > 0 ? Math.max(6, (m.outgoing / maxVal) * plotH) : 0;
    const hIn = m.incoming > 0 ? Math.max(6, (m.incoming / maxVal) * plotH) : 0;
    const xOut = hasAnyIncoming ? (cx - barW - barGap / 2) : (cx - barW / 2);
    const xIn = cx + barGap / 2;
    const yOut = padTop + plotH - hOut;
    const yIn = padTop + plotH - hIn;
    const isSelected = activeMonth === m.monthNumber;
    const isDimmed = activeMonth !== 'all' && !isSelected;

    return `
      <g class="stats-bar-group ${isSelected ? 'is-selected' : ''} ${isDimmed ? 'is-dimmed' : ''}"
        data-month-pick="${m.monthNumber}" data-month-idx="${idx}" tabindex="0" role="button"
        aria-label="${escHtml(m.fullLabel)}: ${m.outgoing} Surat Keluar, ${m.incoming} Surat Masuk">
        <rect x="${(cx - step * 0.44).toFixed(1)}" y="${padTop}" width="${(step * 0.88).toFixed(1)}" height="${plotH + 26}"
          rx="6" fill="${isSelected ? '#EFF6FF' : 'transparent'}" class="stats-bar-hit" />
        ${m.outgoing > 0
          ? `<rect x="${xOut.toFixed(1)}" y="${yOut.toFixed(1)}" width="${barW.toFixed(1)}" height="${hOut.toFixed(1)}" rx="3" fill="#2563EB" />`
          : `<rect x="${xOut.toFixed(1)}" y="${(padTop + plotH - 2).toFixed(1)}" width="${barW.toFixed(1)}" height="2" rx="1" fill="#E2E8F0" />`}
        ${hasAnyIncoming && (m.incoming > 0
          ? `<rect x="${xIn.toFixed(1)}" y="${yIn.toFixed(1)}" width="${barW.toFixed(1)}" height="${hIn.toFixed(1)}" rx="3" fill="#94A3B8" />`
          : `<rect x="${xIn.toFixed(1)}" y="${(padTop + plotH - 2).toFixed(1)}" width="${barW.toFixed(1)}" height="2" rx="1" fill="#E2E8F0" />`)}
        ${(m.outgoing > 0 || m.incoming > 0) && (isSelected || chartHoveredIndex === idx) ? `
          <text x="${(xOut + barW / 2).toFixed(1)}" y="${Math.max(12, yOut - 5).toFixed(1)}" text-anchor="middle"
            font-size="10" font-weight="600" fill="#1D4ED8" font-family="IBM Plex Sans, system-ui, sans-serif">${m.outgoing}</text>
          ${hasAnyIncoming && m.incoming > 0 ? `<text x="${(xIn + barW / 2).toFixed(1)}" y="${Math.max(12, yIn - 5).toFixed(1)}" text-anchor="middle"
            font-size="10" font-weight="600" fill="#475569" font-family="IBM Plex Sans, system-ui, sans-serif">${m.incoming}</text>` : ''}
        ` : ''}
        <text x="${cx.toFixed(1)}" y="${svgHeight - 10}" text-anchor="middle"
          font-size="11.5" font-weight="${isSelected ? '600' : '500'}"
          fill="${isSelected ? '#1D4ED8' : '#64748B'}" font-family="IBM Plex Sans, system-ui, sans-serif">${m.label}</text>
      </g>
    `;
  }).join('');

  return `
    <svg class="stats-svg-chart" viewBox="0 0 ${svgWidth} ${svgHeight}" preserveAspectRatio="xMidYMid meet" role="img"
      aria-label="Grafik tren bulanan Surat Keluar dan Surat Masuk">
      ${gridLines}
      ${bars}
    </svg>
  `;
}

function buildStatusSegmentBarHtml(kpi) {
  const total = Math.max(0, kpi.totalOutgoing || 0);
  if (total === 0) {
    return '<div class="stats-seg-empty">Belum ada surat keluar pada periode ini.</div>';
  }
  const segments = [
    { key: 'sah', label: 'Sah (QR Aktif)', count: kpi.sahCount, color: '#2563EB' },
    { key: 'pending', label: 'Menunggu ACC', count: kpi.pendingAccCount, color: '#D97706' },
    { key: 'rejected', label: 'Ditolak / Revisi', count: kpi.rejectedCount, color: '#DC2626' },
    { key: 'unverified', label: 'Belum QR', count: kpi.unverifiedCount, color: '#CBD5E1' },
    { key: 'revoked', label: 'Dicabut', count: kpi.revokedCount, color: '#64748B' }
  ].filter(seg => seg.count > 0);

  return `
    <div class="stats-seg-track" aria-label="Proporsi status pengesahan surat keluar">
      ${segments.map(seg => {
        const pct = Math.max(3, Math.round((seg.count / total) * 100));
        return `<span class="stats-seg-part" style="width:${pct}%; background:${seg.color};" title="${escHtml(seg.label)}: ${seg.count} surat (${Math.round((seg.count / total) * 100)}%)"></span>`;
      }).join('')}
    </div>
    <div class="stats-seg-legend">
      ${segments.map(seg => {
        const pct = Math.round((seg.count / total) * 100);
        return `
          <div class="stats-seg-legend-item">
            <span class="stats-dot" style="background:${seg.color};"></span>
            <span class="stats-seg-label">${seg.count} ${escHtml(seg.label)}</span>
            <small>${pct}%</small>
          </div>
        `;
      }).join('')}
    </div>
  `;
}

function printRecapHtmlSafely(html) {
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

  // Fallback iframe tersembunyi jika popup diblokir browser/PWA
  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  iframe.srcdoc = html;
  document.body.appendChild(iframe);
  iframe.onload = () => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } catch {
      showToast('Tidak dapat membuka dialog cetak di browser ini.', 'warning');
    }
    setTimeout(() => {
      try { iframe.remove(); } catch {}
    }, 1500);
  };
}

export function renderAnalyticsView(container, { onNavigateTab } = {}) {
  const state = store.getState();
  const analytics = computeCorrespondenceAnalytics({
    outgoingLetters: state.outgoingLetters || [],
    incomingLetters: state.incomingLetters || [],
    vaultTemplates: state.letterVault || [],
    generalDocs: state.generalDocuments || [],
    month: analyticsMonthFilter,
    year: analyticsYearFilter,
    unitFilter: analyticsUnitFilter
  });

  const { filters, kpi, sla, monthlySeries, byTypeCode, byUnit, bySignerRole, incomingByCategory, insights } = analytics;
  const unitLabel = getUnitLabel(analyticsUnitFilter);
  const user = state.authUser;
  const canvasLocked = isCanvasLockedForUser(user);

  const monthOptionsHtml = [
    '<option value="all">Semua Bulan</option>',
    ...AGENDA_MONTH_LABELS.map((label, idx) => {
      const mVal = String(idx + 1).padStart(2, '0');
      return `<option value="${mVal}" ${analyticsMonthFilter === mVal ? 'selected' : ''}>${escHtml(label)}</option>`;
    })
  ].join('');

  const yearOptionsHtml = [
    `<option value="all" ${analyticsYearFilter === 'all' ? 'selected' : ''}>Semua Tahun (${escHtml(filters.chartYear)})</option>`,
    ...filters.availableYears.map(yr => (
      `<option value="${escHtml(yr)}" ${analyticsYearFilter === yr ? 'selected' : ''}>Tahun ${escHtml(yr)}</option>`
    ))
  ].join('');

  const selectedMonthInfo = analyticsMonthFilter !== 'all'
    ? monthlySeries.find(m => m.monthNumber === analyticsMonthFilter)
    : null;

  const outgoingMetaParts = [`${kpi.sahCount} Sah QR`];
  if (kpi.unverifiedCount > 0) outgoingMetaParts.push(`${kpi.unverifiedCount} Belum QR`);
  if (kpi.pendingAccCount > 0) outgoingMetaParts.push(`${kpi.pendingAccCount} Pending`);
  if (kpi.rejectedCount > 0) outgoingMetaParts.push(`${kpi.rejectedCount} Ditolak`);

  const accMetaParts = [`${sla.approveRatePct}% Disetujui`];
  if (sla.measuredCount > 0) accMetaParts.push(`Tercepat ${sla.fastestAccLabel}`);
  else accMetaParts.push('Belum ada durasi ACC');

  const insightCards = insights.slice(0, 4);

  container.innerHTML = `
    <div class="stats-workspace" id="stats-workspace">
      <div class="stats-scroll-inner">
        <!-- HEADER & FILTER BAR -->
        <section class="stats-hero-bar">
          <div class="stats-hero-left">
            <h2>Dashboard Statistik &amp; Rekapitulasi Persuratan</h2>
            <p>Pantau volume surat masuk/keluar, kecepatan pengesahan Kepala Sekolah, distribusi jenis surat, dan cetak laporan resmi.</p>
          </div>
          <div class="stats-filter-bar">
            <label class="stats-filter-field">
              <span>Unit</span>
              <select id="stats-filter-unit" class="stats-filter-select">
                <option value="all" ${analyticsUnitFilter === 'all' ? 'selected' : ''}>Semua Unit (SMP + SMK)</option>
                <option value="smk" ${analyticsUnitFilter === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari</option>
                <option value="smp" ${analyticsUnitFilter === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
              </select>
            </label>
            <label class="stats-filter-field is-month">
              <span>Bulan</span>
              <select id="stats-filter-month" class="stats-filter-select">
                ${monthOptionsHtml}
              </select>
            </label>
            <label class="stats-filter-field is-year">
              <span>Tahun</span>
              <select id="stats-filter-year" class="stats-filter-select">
                ${yearOptionsHtml}
              </select>
            </label>
            ${(analyticsMonthFilter !== 'all' || analyticsYearFilter !== 'all' || analyticsUnitFilter !== 'all') ? `
              <button type="button" id="btn-stats-reset-filter" class="stats-outline-btn stats-reset-btn" title="Reset semua filter">
                ${uiIcon('rotateCcw', 14)}<span>Reset</span>
              </button>
            ` : ''}
            <div class="stats-export-dropdown-wrap">
              <button type="button" id="btn-stats-top-export" class="stats-outline-btn stats-top-export-btn" aria-expanded="${isHeaderExportMenuOpen ? 'true' : 'false'}">
                ${uiIcon('download', 14)}<span>Ekspor Laporan</span>
              </button>
              <div class="stats-export-menu ${isHeaderExportMenuOpen ? '' : 'hidden'}" id="stats-top-export-menu" role="menu">
                ${!canvasLocked ? `<button type="button" data-stats-quick-export="wordpro">${uiIcon('fileEdit', 14)}<span>Buat &amp; Buka di Word Pro</span></button>` : ''}
                <button type="button" data-stats-quick-export="pdf">${uiIcon('download', 14)}<span>Unduh PDF (.pdf)</span></button>
                <button type="button" data-stats-quick-export="docx">${uiIcon('docClean', 14)}<span>Unduh Word (.docx)</span></button>
                <button type="button" data-stats-quick-export="csv">${uiIcon('fileSpreadsheet', 14)}<span>Ekspor Excel (.csv)</span></button>
              </div>
            </div>
          </div>
        </section>

        <!-- 4 KPI UTAMA -->
        <section class="stats-kpi-grid" aria-label="Ringkasan KPI Persuratan">
          <article class="stats-kpi-card">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Surat Keluar</span>
              <span class="stats-kpi-icon">${uiIcon('sendOut', 16)}</span>
            </div>
            <div class="stats-kpi-value">${kpi.totalOutgoing}</div>
            <div class="stats-kpi-sub">${escHtml(outgoingMetaParts.join(' • '))}</div>
          </article>

          <article class="stats-kpi-card">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Surat Masuk</span>
              <span class="stats-kpi-icon">${uiIcon('inbox', 16)}</span>
            </div>
            <div class="stats-kpi-value">${kpi.totalIncoming}</div>
            <div class="stats-kpi-sub">${kpi.driveSyncedIncomingCount} Arsip Google Drive • Total lintas: ${kpi.totalLetters}</div>
          </article>

          <article class="stats-kpi-card">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Rata-rata ACC &amp; Rasio Sah</span>
              <span class="stats-kpi-icon">${uiIcon('clock', 16)}</span>
            </div>
            <div class="stats-kpi-value">${escHtml(sla.avgAccLabel)}</div>
            <div class="stats-kpi-sub">${escHtml(accMetaParts.join(' • '))}</div>
          </article>

          <article class="stats-kpi-card">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Gudang Template &amp; File</span>
              <span class="stats-kpi-icon">${uiIcon('layers', 16)}</span>
            </div>
            <div class="stats-kpi-value">${kpi.totalVaultTemplates + kpi.totalGeneralDocs}</div>
            <div class="stats-kpi-sub">${kpi.totalVaultTemplates} Template (${kpi.lockedMasterCount} Master) • ${kpi.totalGeneralDocs} File</div>
          </article>
        </section>

        <!-- GRAFIK TREN BULANAN + STATUS & DISTRIBUSI UNIT -->
        <section class="stats-main-grid">
          <div class="stats-card stats-chart-card">
            <div class="stats-card-head">
              <h3>Tren Aktivitas Bulanan (${escHtml(filters.chartYear)})</h3>
              <div class="stats-chart-legend">
                <span><i style="background:#2563EB;"></i> Surat Keluar</span>
                <span><i style="background:#94A3B8;"></i> Surat Masuk</span>
              </div>
            </div>
            <div class="stats-chart-wrap" id="stats-chart-wrap">
              ${buildMonthlyBarChartSvg(analytics)}
            </div>
            <div class="stats-chart-foot">
              ${selectedMonthInfo
                ? `Filter aktif: <strong>${escHtml(selectedMonthInfo.fullLabel)} ${escHtml(filters.chartYear)}</strong> (${selectedMonthInfo.outgoing} keluar, ${selectedMonthInfo.incoming} masuk). Klik batang lagi untuk melihat semua bulan.`
                : `Menampilkan rekapitulasi aktivitas surat per bulan pada tahun ${escHtml(filters.chartYear)}.`}
            </div>
          </div>

          <div class="stats-card">
            <div class="stats-card-head">
              <h3>Status Pengesahan &amp; Distribusi Unit</h3>
            </div>

            <div class="stats-subsection">
              <div class="stats-sub-title">Status Verifikasi Surat Keluar</div>
              ${buildStatusSegmentBarHtml(kpi)}
            </div>

            <div class="stats-subsection">
              <div class="stats-sub-title">Perbandingan Unit Sekolah</div>
              <div class="stats-unit-compare">
                <div class="stats-unit-block">
                  <div class="stats-unit-row">
                    <span>SMK IT Al-Hawari</span>
                    <span class="stats-unit-num"><strong>${byUnit.smkOutgoing}</strong> (${byUnit.smkPct}%)</span>
                  </div>
                  <div class="stats-progress-track">
                    <div class="stats-progress-fill" style="width:${byUnit.smkPct}%;"></div>
                  </div>
                </div>
                <div class="stats-unit-block">
                  <div class="stats-unit-row">
                    <span>SMP IT Al-Hawari</span>
                    <span class="stats-unit-num"><strong>${byUnit.smpOutgoing}</strong> (${byUnit.smpPct}%)</span>
                  </div>
                  <div class="stats-progress-track">
                    <div class="stats-progress-fill" style="width:${byUnit.smpPct}%;"></div>
                  </div>
                </div>
              </div>
            </div>

            <div class="stats-subsection">
              <div class="stats-sub-title">Pejabat Penandatanganan</div>
              <div class="stats-mini-chips">
                <span>Kepala Sekolah: <strong>${bySignerRole.kepala_sekolah}</strong></span>
                <span>Tata Usaha: <strong>${bySignerRole.tata_usaha}</strong></span>
                <span>Kepsek &amp; TU: <strong>${bySignerRole.kepsek_dan_tu}</strong></span>
                <span>Mail Merge: <strong>${kpi.mailMergeCount}</strong></span>
              </div>
            </div>
          </div>
        </section>

        <!-- DISTRIBUSI KODE SURAT + RINGKASAN & PEMANTAUAN SISTEM -->
        <section class="stats-two-col">
          <div class="stats-card">
            <div class="stats-card-head">
              <h3>Distribusi Kode &amp; Jenis Surat</h3>
            </div>
            ${byTypeCode.length === 0 ? `
              <div class="stats-empty-inline">Belum ada Surat Keluar pada periode/unit yang dipilih.</div>
            ` : `
              <div class="stats-rank-list">
                ${byTypeCode.slice(0, 8).map(item => `
                  <div class="stats-rank-row">
                    <span class="stats-code-badge">${escHtml(item.code)}</span>
                    <span class="stats-rank-name" title="${escHtml(item.label)}">${escHtml(item.label)}</span>
                    <div class="stats-progress-track is-inline">
                      <div class="stats-progress-fill" style="width:${Math.max(4, item.pct)}%;"></div>
                    </div>
                    <span class="stats-rank-count"><strong>${item.count}</strong> <small>(${item.pct}%)</small></span>
                  </div>
                `).join('')}
              </div>
            `}

            ${incomingByCategory.length > 0 ? `
              <div class="stats-subsection" style="margin-top:8px;">
                <div class="stats-sub-title">Kategori Surat Masuk</div>
                <div class="stats-mini-chips">
                  ${incomingByCategory.map(c => `<span>${escHtml(c.category)}: <strong>${c.count}</strong> (${c.pct}%)</span>`).join('')}
                </div>
              </div>
            ` : ''}
          </div>

          <div class="stats-card">
            <div class="stats-card-head">
              <h3>Ringkasan &amp; Pemantauan Sistem</h3>
              ${sla.pendingBottlenecks.length > 0 ? `
                <button type="button" id="btn-stats-open-acc" class="stats-outline-btn stats-acc-btn">
                  ${uiIcon('shieldCheck', 14)}<span>Buka Antrean ACC (${sla.pendingBottlenecks.length})</span>
                </button>
              ` : ''}
            </div>

            ${sla.pendingBottlenecks.length > 0 ? `
              <div class="stats-bottleneck-box">
                <div class="stats-sub-title">Antrean ACC Menunggu Terlama</div>
                <div class="stats-bottleneck-list">
                  ${sla.pendingBottlenecks.slice(0, 3).map(b => `
                    <div class="stats-bottleneck-item">
                      <div style="min-width:0;">
                        <strong>${escHtml(b.title)}</strong>
                        <small>${escHtml(b.nomorSurat)} · ${escHtml(b.recipientName)}</small>
                      </div>
                      <span class="stats-wait-badge">${uiIcon('clock', 12)} ${escHtml(b.waitLabel)}</span>
                    </div>
                  `).join('')}
                </div>
              </div>
            ` : ''}

            <div class="stats-insights-grid">
              ${insightCards.map(ins => `
                <div class="stats-insight-card is-${escHtml(ins.level)}">
                  <span class="stats-insight-icon">${uiIcon(
                    ins.level === 'success' ? 'checkCircle' : (ins.level === 'warning' ? 'alertTriangle' : 'info'),
                    16
                  )}</span>
                  <div class="stats-insight-copy">
                    <strong>${escHtml(ins.title)}</strong>
                    <p>${escHtml(ins.detail)}</p>
                  </div>
                </div>
              `).join('')}
            </div>
          </div>
        </section>

        <!-- BAR LAPORAN REKAPITULASI OTOMATIS -->
        <section class="stats-card stats-report-bar-card" id="stats-report-studio" aria-label="Generator Laporan Rekapitulasi Otomatis">
          <div class="stats-report-bar-row">
            <div class="stats-report-bar-title">
              <h3>Laporan Rekapitulasi Otomatis (${escHtml(unitLabel)})</h3>
              <button type="button" id="btn-stats-toggle-report-opts" class="stats-link-btn" aria-expanded="${isReportOptionsOpen ? 'true' : 'false'}">
                <span>${isReportOptionsOpen ? 'Sembunyikan opsi' : 'Atur judul & narasi AI'}</span>
              </button>
            </div>
            <div class="stats-report-actions">
              ${!canvasLocked ? `
                <button type="button" id="btn-stats-open-wordpro" class="stats-primary-btn">
                  ${uiIcon('fileEdit', 15)}<span>Buat &amp; Buka di Word Pro</span>
                </button>
              ` : ''}
              <button type="button" id="btn-stats-print-pdf" class="${canvasLocked ? 'stats-primary-btn' : 'stats-outline-btn'}">
                ${uiIcon('download', 14)}<span>Unduh PDF (.pdf)</span>
              </button>
              <button type="button" id="btn-stats-download-docx" class="stats-outline-btn">
                ${uiIcon('docClean', 14)}<span>Unduh Word (.docx)</span>
              </button>
              <button type="button" id="btn-stats-export-csv" class="stats-outline-btn">
                ${uiIcon('fileSpreadsheet', 14)}<span>Ekspor Excel (.csv)</span>
              </button>
            </div>
          </div>

          <div class="stats-report-options ${isReportOptionsOpen ? '' : 'hidden'}" id="stats-report-options-panel">
            <div class="stats-report-config">
              <div class="stats-report-fields">
                <label class="stats-field-block">
                  <span>Judul Laporan Resmi</span>
                  <input type="text" id="stats-report-title" class="form-control" value="${escHtml(customReportTitle)}"
                    placeholder="LAPORAN REKAPITULASI ADMINISTRASI PERSURATAN">
                </label>
                <div class="stats-check-row">
                  <label class="stats-check-label">
                    <input type="checkbox" id="stats-inc-outgoing" ${includeOutgoingInReport ? 'checked' : ''}>
                    <span>Sertakan Tabel Daftar Surat Keluar (${kpi.totalOutgoing})</span>
                  </label>
                  <label class="stats-check-label">
                    <input type="checkbox" id="stats-inc-incoming" ${includeIncomingInReport ? 'checked' : ''}>
                    <span>Sertakan Tabel Daftar Surat Masuk (${kpi.totalIncoming})</span>
                  </label>
                </div>
              </div>

              <div class="stats-narrative-box">
                <div class="stats-narrative-head">
                  <span>Ringkasan Eksekutif / Evaluasi Pimpinan</span>
                  <button type="button" id="btn-stats-ai-narrative" class="stats-outline-btn"
                    ${isGeneratingAiNarrative ? 'disabled' : ''}>
                    ${uiIcon('sparkle', 13)}<span>${isGeneratingAiNarrative ? 'Menyusun...' : 'Perkaya Narasi dengan AI'}</span>
                  </button>
                </div>
                <textarea id="stats-ai-narrative-input" class="form-control" rows="3"
                  placeholder="Kosongkan, tulis evaluasi manual, atau klik 'Perkaya Narasi dengan AI'...">${escHtml(aiNarrativeDraft)}</textarea>
              </div>
            </div>
          </div>
        </section>
      </div>
    </div>
  `;

  // Bind Filter Listeners
  container.querySelector('#stats-filter-unit')?.addEventListener('change', (e) => {
    analyticsUnitFilter = e.target.value || 'all';
    renderAnalyticsView(container, { onNavigateTab });
  });
  container.querySelector('#stats-filter-month')?.addEventListener('change', (e) => {
    analyticsMonthFilter = e.target.value || 'all';
    renderAnalyticsView(container, { onNavigateTab });
  });
  container.querySelector('#stats-filter-year')?.addEventListener('change', (e) => {
    analyticsYearFilter = e.target.value || 'all';
    renderAnalyticsView(container, { onNavigateTab });
  });
  container.querySelector('#btn-stats-reset-filter')?.addEventListener('click', () => {
    analyticsMonthFilter = 'all';
    analyticsYearFilter = 'all';
    analyticsUnitFilter = 'all';
    chartHoveredIndex = -1;
    renderAnalyticsView(container, { onNavigateTab });
  });

  // Interaksi klik & keyboard pada batang grafik bulanan
  container.querySelectorAll('[data-month-pick]').forEach(groupEl => {
    const pickMonth = () => {
      const m = groupEl.dataset.monthPick;
      analyticsMonthFilter = analyticsMonthFilter === m ? 'all' : m;
      renderAnalyticsView(container, { onNavigateTab });
    };
    groupEl.addEventListener('click', pickMonth);
    groupEl.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        pickMonth();
      }
    });
  });

  // Bind toggle opsi laporan & dropdown ekspor header
  const topExportBtn = container.querySelector('#btn-stats-top-export');
  const topExportMenu = container.querySelector('#stats-top-export-menu');
  topExportBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    isHeaderExportMenuOpen = !isHeaderExportMenuOpen;
    topExportMenu?.classList.toggle('hidden', !isHeaderExportMenuOpen);
    topExportBtn.setAttribute('aria-expanded', isHeaderExportMenuOpen ? 'true' : 'false');
  });
  container.querySelector('#stats-workspace')?.addEventListener('click', (e) => {
    if (isHeaderExportMenuOpen && !e.target.closest('.stats-export-dropdown-wrap')) {
      isHeaderExportMenuOpen = false;
      topExportMenu?.classList.add('hidden');
      topExportBtn?.setAttribute('aria-expanded', 'false');
    }
  });
  container.querySelectorAll('[data-stats-quick-export]').forEach(btn => {
    btn.addEventListener('click', () => {
      isHeaderExportMenuOpen = false;
      topExportMenu?.classList.add('hidden');
      const action = btn.dataset.statsQuickExport;
      if (action === 'wordpro') container.querySelector('#btn-stats-open-wordpro')?.click();
      else if (action === 'pdf') container.querySelector('#btn-stats-print-pdf')?.click();
      else if (action === 'docx') container.querySelector('#btn-stats-download-docx')?.click();
      else if (action === 'csv') container.querySelector('#btn-stats-export-csv')?.click();
    });
  });

  const toggleOptsBtn = container.querySelector('#btn-stats-toggle-report-opts');
  const optsPanel = container.querySelector('#stats-report-options-panel');
  toggleOptsBtn?.addEventListener('click', () => {
    isReportOptionsOpen = !isReportOptionsOpen;
    optsPanel?.classList.toggle('hidden', !isReportOptionsOpen);
    toggleOptsBtn.setAttribute('aria-expanded', isReportOptionsOpen ? 'true' : 'false');
    const lbl = toggleOptsBtn.querySelector('span');
    if (lbl) lbl.textContent = isReportOptionsOpen ? 'Sembunyikan opsi' : 'Atur judul & narasi AI';
  });

  // Tombol navigasi cepat ke Antrean ACC
  container.querySelector('#btn-stats-open-acc')?.addEventListener('click', () => {
    onNavigateTab?.('acc-queue');
  });

  // Sinkron input konfigurasi laporan
  container.querySelector('#stats-report-title')?.addEventListener('input', (e) => {
    customReportTitle = e.target.value || 'LAPORAN REKAPITULASI ADMINISTRASI PERSURATAN';
  });
  container.querySelector('#stats-inc-outgoing')?.addEventListener('change', (e) => {
    includeOutgoingInReport = Boolean(e.target.checked);
  });
  container.querySelector('#stats-inc-incoming')?.addEventListener('change', (e) => {
    includeIncomingInReport = Boolean(e.target.checked);
  });
  container.querySelector('#stats-ai-narrative-input')?.addEventListener('input', (e) => {
    aiNarrativeDraft = e.target.value;
  });

  // Helper pembentuk docModel laporan
  const buildCurrentReportDocModel = () => {
    const targetSchool = resolveReportSchoolProfile(store.getState(), analyticsUnitFilter);
    return buildRecapReportDocModel(analytics, {
      schoolProfile: targetSchool,
      reportTitle: (customReportTitle || 'LAPORAN REKAPITULASI ADMINISTRASI PERSURATAN').trim(),
      periodLabel: filters.periodLabel,
      unitLabel,
      includeOutgoingTable: includeOutgoingInReport,
      includeIncomingTable: includeIncomingInReport,
      aiNarrative: aiNarrativeDraft
    });
  };

  // 1. Perkaya Narasi Laporan dengan AI
  container.querySelector('#btn-stats-ai-narrative')?.addEventListener('click', async () => {
    const aiCfg = getActiveAiConfig();
    if (!aiCfg?.apiKey && !aiCfg?.useProxy) {
      showToast('Kunci API AI belum diatur. Silakan tambahkan kunci di menu Gudang API.', 'warning');
      return;
    }
    isGeneratingAiNarrative = true;
    renderAnalyticsView(container, { onNavigateTab });
    try {
      const topTypesText = byTypeCode.slice(0, 5).map(t => `${t.code} (${t.count})`).join(', ') || 'Belum ada';
      const prompt = [
        `Susun 2 paragraf ringkasan eksekutif berbahasa Indonesia resmi tata usaha sekolah untuk Laporan Rekapitulasi Persuratan ${unitLabel} periode ${filters.periodLabel}.`,
        `Gunakan HANYA angka faktual berikut (jangan mengarang angka):`,
        `- Surat Keluar: ${kpi.totalOutgoing} (${kpi.sahCount} SAH QR, ${kpi.pendingAccCount} Menunggu ACC, ${kpi.rejectedCount} Ditolak)`,
        `- Surat Masuk: ${kpi.totalIncoming} (${kpi.driveSyncedIncomingCount} tersinkron Drive)`,
        `- Kecepatan rata-rata ACC Kepsek: ${sla.avgAccLabel} (tingkat persetujuan ${sla.approveRatePct}%)`,
        `- Jenis surat terbanyak: ${topTypesText}`,
        `- Bulan tersibuk tahun ${filters.chartYear}: ${analytics.busiestMonth?.fullLabel || '-'} (${analytics.busiestMonth?.total || 0} surat)`,
        `- Gudang Template: ${kpi.totalVaultTemplates} template; Gudang File: ${kpi.totalGeneralDocs} berkas (${kpi.totalGeneralSizeLabel}).`,
        `Tuliskan langsung isi 2 paragraf evaluasi & rekomendasi singkat tanpa bullet dan tanpa header markdown.`
      ].join('\n');

      const aiText = await executeAiRequest({
        config: aiCfg,
        prompt,
        systemPrompt: 'Anda adalah asisten analis administrasi tata usaha sekolah di Indonesia. Tulis bahasa baku, ringkas, objektif, dan akurat berdasarkan angka yang diberikan.',
        maxOutputTokens: 1024
      });
      aiNarrativeDraft = String(aiText || '').trim();
      showToast('Narasi ringkasan eksekutif AI berhasil disusun.', 'success');
    } catch (err) {
      showToast(`Gagal menyusun narasi AI: ${err?.message || 'cek konfigurasi Gudang API'}`, 'error');
    } finally {
      isGeneratingAiNarrative = false;
      renderAnalyticsView(container, { onNavigateTab });
    }
  });

  // 2. Buat & Buka di Word Pro
  container.querySelector('#btn-stats-open-wordpro')?.addEventListener('click', () => {
    const reportDoc = buildCurrentReportDocModel();
    const targetSchool = resolveReportSchoolProfile(store.getState(), analyticsUnitFilter);
    store.setState({
      activeVaultId: null,
      activeSmartVaultId: null,
      activeUploadedDocx: null,
      document: reportDoc,
      smartDocument: {
        pages: [],
        pendingDocModel: reportDoc,
        targetUnitId: targetSchool.unitId || 'smk',
        schoolProfile: targetSchool,
        isBlankDraft: false,
        meta: reportDoc.meta,
        updatedAt: new Date().toISOString()
      }
    }, true);
    showToast('Laporan rekapitulasi siap diedit di Word Pro.', 'success');
    onNavigateTab?.('smart-canvas');
  });

  // 3. Unduh langsung Word (.docx)
  container.querySelector('#btn-stats-download-docx')?.addEventListener('click', async () => {
    const btn = container.querySelector('#btn-stats-download-docx');
    if (btn) btn.disabled = true;
    try {
      const reportDoc = buildCurrentReportDocModel();
      const blob = await renderDocx(reportDoc, 'blob');
      const safeName = `Laporan_Rekap_Persuratan_${analyticsUnitFilter}_${filters.chartYear}.docx`.replace(/\s+/g, '_');
      downloadFile(blob, safeName, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      showToast('File Word laporan rekapitulasi berhasil diunduh.', 'success');
    } catch (err) {
      showToast(`Gagal membuat file .docx: ${err?.message || 'error tidak diketahui'}`, 'error');
    } finally {
      if (btn) btn.disabled = false;
    }
  });

  // 4. Cetak / PDF Laporan
  container.querySelector('#btn-stats-print-pdf')?.addEventListener('click', () => {
    const targetSchool = resolveReportSchoolProfile(store.getState(), analyticsUnitFilter);
    const html = buildPrintableRecapHtml(analytics, {
      schoolProfile: targetSchool,
      periodLabel: filters.periodLabel,
      unitLabel,
      aiNarrative: aiNarrativeDraft
    });
    printRecapHtmlSafely(html);
  });

  // 5. Ekspor Excel (.csv)
  container.querySelector('#btn-stats-export-csv')?.addEventListener('click', () => {
    const csv = buildRecapSpreadsheetCsv(analytics, {
      schoolName: unitLabel,
      periodLabel: filters.periodLabel,
      unitLabel
    });
    const safeName = `Laporan_Statistik_Persuratan_${analyticsUnitFilter}_${filters.chartYear}.csv`.replace(/\s+/g, '_');
    downloadFile(csv, safeName, 'text/csv;charset=utf-8');
    showToast('Laporan Excel (.csv) berhasil diunduh.', 'success');
  });
}
