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
  const svgHeight = 230;
  const padLeft = 36;
  const padRight = 14;
  const padTop = 18;
  const padBottom = 32;
  const plotW = svgWidth - padLeft - padRight;
  const plotH = svgHeight - padTop - padBottom;
  const step = plotW / 12;
  const barW = Math.max(10, Math.min(18, step * 0.28));
  const barGap = 4;

  const yTicks = [0, Math.ceil(maxVal / 2), maxVal];
  const uniqueTicks = [...new Set(yTicks)];

  const gridLines = uniqueTicks.map((val) => {
    const ratio = val / maxVal;
    const y = padTop + plotH - ratio * plotH;
    return `
      <g>
        <line x1="${padLeft}" y1="${y.toFixed(1)}" x2="${svgWidth - padRight}" y2="${y.toFixed(1)}"
          stroke="#E2E8F0" stroke-width="1" stroke-dasharray="${val === 0 ? '0' : '3 3'}" />
        <text x="${padLeft - 6}" y="${(y + 3.5).toFixed(1)}" text-anchor="end"
          font-size="10" fill="#64748B" font-family="system-ui, sans-serif">${val}</text>
      </g>
    `;
  }).join('');

  const bars = series.map((m, idx) => {
    const cx = padLeft + idx * step + step / 2;
    const hOut = m.outgoing > 0 ? Math.max(4, (m.outgoing / maxVal) * plotH) : 0;
    const hIn = m.incoming > 0 ? Math.max(4, (m.incoming / maxVal) * plotH) : 0;
    const xOut = cx - barW - barGap / 2;
    const xIn = cx + barGap / 2;
    const yOut = padTop + plotH - hOut;
    const yIn = padTop + plotH - hIn;
    const isSelected = activeMonth === m.monthNumber;
    const isDimmed = activeMonth !== 'all' && !isSelected;

    return `
      <g class="stats-bar-group ${isSelected ? 'is-selected' : ''} ${isDimmed ? 'is-dimmed' : ''}"
        data-month-pick="${m.monthNumber}" data-month-idx="${idx}" tabindex="0" role="button"
        aria-label="${escHtml(m.fullLabel)}: ${m.outgoing} Surat Keluar, ${m.incoming} Surat Masuk">
        <rect x="${(cx - step * 0.44).toFixed(1)}" y="${padTop}" width="${(step * 0.88).toFixed(1)}" height="${plotH + 22}"
          rx="6" fill="${isSelected ? '#EFF6FF' : 'transparent'}" class="stats-bar-hit" />
        ${m.outgoing > 0
          ? `<rect x="${xOut.toFixed(1)}" y="${yOut.toFixed(1)}" width="${barW.toFixed(1)}" height="${hOut.toFixed(1)}" rx="3.5" fill="#2563EB" />`
          : `<rect x="${xOut.toFixed(1)}" y="${(padTop + plotH - 2).toFixed(1)}" width="${barW.toFixed(1)}" height="2" rx="1" fill="#CBD5E1" />`}
        ${m.incoming > 0
          ? `<rect x="${xIn.toFixed(1)}" y="${yIn.toFixed(1)}" width="${barW.toFixed(1)}" height="${hIn.toFixed(1)}" rx="3.5" fill="#10B981" />`
          : `<rect x="${xIn.toFixed(1)}" y="${(padTop + plotH - 2).toFixed(1)}" width="${barW.toFixed(1)}" height="2" rx="1" fill="#CBD5E1" />`}
        ${(m.outgoing > 0 || m.incoming > 0) && (isSelected || chartHoveredIndex === idx) ? `
          <text x="${(xOut + barW / 2).toFixed(1)}" y="${Math.max(11, yOut - 4).toFixed(1)}" text-anchor="middle"
            font-size="9.5" font-weight="700" fill="#1D4ED8" font-family="system-ui, sans-serif">${m.outgoing}</text>
          <text x="${(xIn + barW / 2).toFixed(1)}" y="${Math.max(11, yIn - 4).toFixed(1)}" text-anchor="middle"
            font-size="9.5" font-weight="700" fill="#047857" font-family="system-ui, sans-serif">${m.incoming}</text>
        ` : ''}
        <text x="${cx.toFixed(1)}" y="${svgHeight - 10}" text-anchor="middle"
          font-size="11" font-weight="${isSelected ? '700' : '500'}"
          fill="${isSelected ? '#1D4ED8' : '#475569'}" font-family="system-ui, sans-serif">${m.label}</text>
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
    { key: 'sah', label: 'Sah (QR Aktif)', count: kpi.sahCount, color: '#16A34A' },
    { key: 'pending', label: 'Menunggu ACC', count: kpi.pendingAccCount, color: '#F59E0B' },
    { key: 'rejected', label: 'Ditolak / Revisi', count: kpi.rejectedCount, color: '#EF4444' },
    { key: 'unverified', label: 'Belum QR', count: kpi.unverifiedCount, color: '#94A3B8' },
    { key: 'revoked', label: 'Dicabut', count: kpi.revokedCount, color: '#475569' }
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
            <span class="stats-seg-label">${escHtml(seg.label)}</span>
            <strong>${seg.count}</strong>
            <small>(${pct}%)</small>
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
    `<option value="all" ${analyticsYearFilter === 'all' ? 'selected' : ''}>Semua Tahun</option>`,
    ...filters.availableYears.map(yr => (
      `<option value="${escHtml(yr)}" ${analyticsYearFilter === yr ? 'selected' : ''}>Tahun ${escHtml(yr)}</option>`
    ))
  ].join('');

  const selectedMonthInfo = analyticsMonthFilter !== 'all'
    ? monthlySeries.find(m => m.monthNumber === analyticsMonthFilter)
    : null;

  container.innerHTML = `
    <div class="stats-workspace" id="stats-workspace">
      <div class="stats-scroll-inner">
        <!-- HEADER & FILTER BAR -->
        <section class="stats-hero-bar">
          <div class="stats-hero-left">
            <div class="stats-hero-badge">${uiIcon('barChart', 14)}<span>Analitik &amp; Laporan Otomatis</span></div>
            <h2>Dashboard Statistik &amp; Rekapitulasi Persuratan</h2>
            <p>Pantau volume surat masuk/keluar, kecepatan pengesahan Kepala Sekolah, distribusi jenis surat, hingga cetak laporan resmi satu klik.</p>
          </div>
          <div class="stats-filter-bar">
            <label class="stats-filter-field">
              <span>Unit Sekolah</span>
              <select id="stats-filter-unit" class="form-control">
                <option value="all" ${analyticsUnitFilter === 'all' ? 'selected' : ''}>Semua Unit (SMP + SMK)</option>
                <option value="smk" ${analyticsUnitFilter === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari</option>
                <option value="smp" ${analyticsUnitFilter === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
              </select>
            </label>
            <label class="stats-filter-field">
              <span>Bulan</span>
              <select id="stats-filter-month" class="form-control">
                ${monthOptionsHtml}
              </select>
            </label>
            <label class="stats-filter-field">
              <span>Tahun</span>
              <select id="stats-filter-year" class="form-control">
                ${yearOptionsHtml}
              </select>
            </label>
            ${(analyticsMonthFilter !== 'all' || analyticsYearFilter !== 'all' || analyticsUnitFilter !== 'all') ? `
              <button type="button" id="btn-stats-reset-filter" class="btn btn-sm btn-secondary stats-reset-btn">
                ${uiIcon('rotateCcw', 14)}<span>Reset</span>
              </button>
            ` : ''}
          </div>
        </section>

        <!-- 4 KPI UTAMA -->
        <section class="stats-kpi-grid" aria-label="Ringkasan KPI Persuratan">
          <article class="stats-kpi-card is-blue">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Surat Keluar</span>
              <span class="stats-kpi-icon">${uiIcon('sendOut', 17)}</span>
            </div>
            <div class="stats-kpi-value">${kpi.totalOutgoing}</div>
            <div class="stats-kpi-sub">
              <span class="stats-pill is-green">${kpi.sahCount} SAH QR</span>
              ${kpi.pendingAccCount > 0 ? `<span class="stats-pill is-amber">${kpi.pendingAccCount} Pending</span>` : ''}
              ${kpi.rejectedCount > 0 ? `<span class="stats-pill is-red">${kpi.rejectedCount} Ditolak</span>` : ''}
            </div>
          </article>

          <article class="stats-kpi-card is-emerald">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Surat Masuk</span>
              <span class="stats-kpi-icon">${uiIcon('inbox', 17)}</span>
            </div>
            <div class="stats-kpi-value">${kpi.totalIncoming}</div>
            <div class="stats-kpi-sub">
              <span class="stats-pill is-slate">${kpi.driveSyncedIncomingCount} arsip di Google Drive</span>
              <span>Total lintas surat: <strong>${kpi.totalLetters}</strong></span>
            </div>
          </article>

          <article class="stats-kpi-card is-indigo">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Kecepatan ACC &amp; Rasio Sah</span>
              <span class="stats-kpi-icon">${uiIcon('clock', 17)}</span>
            </div>
            <div class="stats-kpi-value">${escHtml(sla.avgAccLabel)}</div>
            <div class="stats-kpi-sub">
              <span class="stats-pill is-blue">${sla.approveRatePct}% Disetujui</span>
              <span>${sla.measuredCount > 0 ? `Tercepat ${escHtml(sla.fastestAccLabel)} · Terlama ${escHtml(sla.slowestAccLabel)}` : 'Belum ada data durasi ACC'}</span>
            </div>
          </article>

          <article class="stats-kpi-card is-amber">
            <div class="stats-kpi-top">
              <span class="stats-kpi-label">Gudang Template &amp; File</span>
              <span class="stats-kpi-icon">${uiIcon('layers', 17)}</span>
            </div>
            <div class="stats-kpi-value">${kpi.totalVaultTemplates + kpi.totalGeneralDocs}</div>
            <div class="stats-kpi-sub">
              <span class="stats-pill is-slate">${kpi.totalVaultTemplates} Template (${kpi.lockedMasterCount} Master)</span>
              <span>${kpi.totalGeneralDocs} File · ${escHtml(kpi.totalGeneralSizeLabel)}</span>
            </div>
          </article>
        </section>

        <!-- GRAFIK TREN BULANAN + DISTRIBUSI UNIT/STATUS -->
        <section class="stats-main-grid">
          <div class="stats-card stats-chart-card">
            <div class="stats-card-head">
              <div>
                <h3>Tren Aktivitas Bulanan (${escHtml(filters.chartYear)})</h3>
                <p>Klik batang bulan pada grafik untuk memfilter metrik bulan tersebut secara langsung.</p>
              </div>
              <div class="stats-chart-legend">
                <span><i style="background:#2563EB;"></i> Surat Keluar</span>
                <span><i style="background:#10B981;"></i> Surat Masuk</span>
              </div>
            </div>
            <div class="stats-chart-wrap" id="stats-chart-wrap">
              ${buildMonthlyBarChartSvg(analytics)}
            </div>
            <div class="stats-chart-foot">
              ${selectedMonthInfo
                ? `<span>Filter bulan aktif: <strong>${escHtml(selectedMonthInfo.fullLabel)} ${escHtml(filters.chartYear)}</strong> (${selectedMonthInfo.outgoing} keluar, ${selectedMonthInfo.incoming} masuk). Klik lagi untuk melihat semua bulan.</span>`
                : (analytics.busiestMonth && analytics.busiestMonth.total > 0
                    ? `<span>Bulan tersibuk: <strong>${escHtml(analytics.busiestMonth.fullLabel)} ${escHtml(filters.chartYear)}</strong> dengan total <strong>${analytics.busiestMonth.total} surat</strong> (${analytics.busiestMonth.outgoing} keluar, ${analytics.busiestMonth.incoming} masuk).</span>`
                    : `<span>Belum ada aktivitas surat tercatat pada tahun ${escHtml(filters.chartYear)}.</span>`)}
            </div>
          </div>

          <div class="stats-card">
            <div class="stats-card-head">
              <div>
                <h3>Status Pengesahan &amp; Distribusi Unit</h3>
                <p>Proporsi status QR Surat Keluar, perbandingan unit, &amp; penandatangan.</p>
              </div>
            </div>

            <div class="stats-subsection">
              <div class="stats-sub-title">Status Verifikasi Surat Keluar</div>
              ${buildStatusSegmentBarHtml(kpi)}
            </div>

            <div class="stats-subsection">
              <div class="stats-sub-title">Perbandingan Unit Sekolah (Surat Keluar)</div>
              <div class="stats-unit-compare">
                <div class="stats-unit-row">
                  <span>SMK IT Al-Hawari</span>
                  <strong>${byUnit.smkOutgoing} (${byUnit.smkPct}%)</strong>
                </div>
                <div class="stats-progress-track">
                  <div class="stats-progress-fill is-blue" style="width:${byUnit.smkPct}%;"></div>
                </div>
                <div class="stats-unit-row">
                  <span>SMP IT Al-Hawari</span>
                  <strong>${byUnit.smpOutgoing} (${byUnit.smpPct}%)</strong>
                </div>
                <div class="stats-progress-track">
                  <div class="stats-progress-fill is-emerald" style="width:${byUnit.smpPct}%;"></div>
                </div>
              </div>
            </div>

            <div class="stats-subsection">
              <div class="stats-sub-title">Pejabat Penandatangan</div>
              <div class="stats-mini-chips">
                <span>Kepala Sekolah: <strong>${bySignerRole.kepala_sekolah}</strong></span>
                <span>Tata Usaha: <strong>${bySignerRole.tata_usaha}</strong></span>
                <span>Kepsek &amp; TU: <strong>${bySignerRole.kepsek_dan_tu}</strong></span>
                <span>Mail Merge: <strong>${kpi.mailMergeCount}</strong></span>
              </div>
            </div>
          </div>
        </section>

        <!-- DISTRIBUSI JENIS SURAT + ANTREAN TERTUNDA & INSIGHT -->
        <section class="stats-two-col">
          <div class="stats-card">
            <div class="stats-card-head">
              <div>
                <h3>Distribusi Kode &amp; Jenis Surat</h3>
                <p>Jenis surat paling sering diterbitkan pada periode ${escHtml(filters.periodLabel)}.</p>
              </div>
              <span class="stats-badge-muted">${byTypeCode.length} jenis aktif</span>
            </div>
            ${byTypeCode.length === 0 ? `
              <div class="stats-empty-inline">Belum ada Surat Keluar pada periode/unit yang dipilih.</div>
            ` : `
              <div class="stats-rank-list">
                ${byTypeCode.slice(0, 10).map(item => `
                  <div class="stats-rank-row">
                    <div class="stats-rank-meta">
                      <span class="stats-code-badge">${escHtml(item.code)}</span>
                      <span class="stats-rank-name" title="${escHtml(item.label)}">${escHtml(item.label)}</span>
                      <span class="stats-rank-count"><strong>${item.count}</strong> <small>(${item.pct}%)</small></span>
                    </div>
                    <div class="stats-progress-track is-thin">
                      <div class="stats-progress-fill is-blue" style="width:${Math.max(4, item.pct)}%;"></div>
                    </div>
                  </div>
                `).join('')}
              </div>
            `}

            ${incomingByCategory.length > 0 ? `
              <div class="stats-subsection" style="margin-top:16px;">
                <div class="stats-sub-title">Kategori Surat Masuk</div>
                <div class="stats-mini-chips">
                  ${incomingByCategory.map(c => `<span>${escHtml(c.category)}: <strong>${c.count}</strong> (${c.pct}%)</span>`).join('')}
                </div>
              </div>
            ` : ''}
          </div>

          <div class="stats-card">
            <div class="stats-card-head">
              <div>
                <h3>Pemantauan Antrean ACC &amp; Insight Sistem</h3>
                <p>Deteksi cepat surat menunggu persetujuan &amp; ringkasan otomatis.</p>
              </div>
              ${sla.pendingBottlenecks.length > 0 ? `
                <button type="button" id="btn-stats-open-acc" class="btn btn-sm btn-primary">
                  ${uiIcon('shieldCheck', 14)}<span>Buka Antrean ACC (${sla.pendingBottlenecks.length})</span>
                </button>
              ` : ''}
            </div>

            ${sla.pendingBottlenecks.length > 0 ? `
              <div class="stats-bottleneck-box">
                <div class="stats-sub-title">Antrean ACC Menunggu Terlama</div>
                <div class="stats-bottleneck-list">
                  ${sla.pendingBottlenecks.slice(0, 4).map(b => `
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

            <div class="stats-insights-list">
              ${insights.map(ins => `
                <div class="stats-insight-item is-${escHtml(ins.level)}">
                  <span class="stats-insight-icon">${uiIcon(
                    ins.level === 'success' ? 'checkCircle' : (ins.level === 'warning' ? 'alertTriangle' : 'info'),
                    15
                  )}</span>
                  <div>
                    <strong>${escHtml(ins.title)}</strong>
                    <p>${escHtml(ins.detail)}</p>
                  </div>
                </div>
              `).join('')}
            </div>
          </div>
        </section>

        <!-- PUSAT PEMBUATAN LAPORAN REKAPITULASI OTOMATIS -->
        <section class="stats-card stats-report-studio" aria-label="Generator Laporan Rekapitulasi Otomatis">
          <div class="stats-card-head">
            <div>
              <div class="stats-hero-badge is-green">${uiIcon('fileCheck', 14)}<span>Generator Laporan Resmi</span></div>
              <h3>Laporan Rekapitulasi Otomatis (${escHtml(unitLabel)} · ${escHtml(filters.periodLabel)})</h3>
              <p>Susun laporan lengkap berkop sekolah berisi tabel kinerja KPI, rekap 12 bulan, distribusi jenis surat, dan lampiran daftar surat dalam sekali klik.</p>
            </div>
          </div>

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
                <span>Ringkasan Eksekutif / Evaluasi Pimpinan (Opsional, ikut masuk ke laporan)</span>
                <button type="button" id="btn-stats-ai-narrative" class="btn btn-sm btn-secondary"
                  ${isGeneratingAiNarrative ? 'disabled' : ''}>
                  ${uiIcon('sparkle', 14)}<span>${isGeneratingAiNarrative ? 'Menyusun Narasi AI...' : 'Perkaya Narasi dengan AI'}</span>
                </button>
              </div>
              <textarea id="stats-ai-narrative-input" class="form-control" rows="3"
                placeholder="Kosongkan atau tulis evaluasi manual, atau klik 'Perkaya Narasi dengan AI' untuk menyusun evaluasi otomatis berbasis angka KPI di atas...">${escHtml(aiNarrativeDraft)}</textarea>
            </div>
          </div>

          <div class="stats-report-actions">
            ${!canvasLocked ? `
              <button type="button" id="btn-stats-open-wordpro" class="btn btn-primary">
                ${uiIcon('fileEdit', 15)}<span>Buat &amp; Buka di Word Pro</span>
              </button>
            ` : ''}
            <button type="button" id="btn-stats-download-docx" class="btn ${canvasLocked ? 'btn-primary' : 'btn-secondary'}">
              ${uiIcon('download', 15)}<span>Unduh Word (.docx)</span>
            </button>
            <button type="button" id="btn-stats-print-pdf" class="btn btn-secondary">
              ${uiIcon('printer', 15)}<span>Cetak / PDF Laporan</span>
            </button>
            <button type="button" id="btn-stats-export-csv" class="btn btn-secondary">
              ${uiIcon('fileSpreadsheet', 15)}<span>Ekspor Excel (.csv)</span>
            </button>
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
