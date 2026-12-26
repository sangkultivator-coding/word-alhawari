/**
 * outgoingLettersView.js - Dashboard & Buku Catatan Surat Keluar Resmi (Arsip Tetap / Terkunci)
 * Berbeda dengan Gudang Surat (yang berisi template/draf yang dapat diedit & digunakan kembali),
 * Surat Keluar bersifat permanen/terkunci (tidak dapat diedit), memiliki nomor urut tersusun,
 * serta menampilkan daftar surat berdasarkan atas nama penerima atau judul surat.
 */

import { store } from '../state.js';
import { renderDocx } from '../docx/render.js';
import { prepareDocModelForDocxExport } from '../letters/imageMedia.js';
import { exportPaperSheetsToPdf, exportDocModelToVectorPdf } from '../utils/pdfExport.js';
import { runBatchPdfZipInWorker, runBatchDocxZipInWorker } from '../workers/workerClient.js';
import { createZipPackage } from '../utils/zip.js';
import { sanitizeDocumentHtml, sanitizeSafeUrl } from '../utils/htmlSanitizer.js';
import { hydrateCombinedMailMergeMedia } from '../letters/mailMerge.js';
import { resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import { downloadFile } from '../utils/download.js';
import { showToast } from './notification.js';
import { LETTER_TYPE_CODES } from '../letters/numbering.js';
import { normalizeHeaderFooter, normalizeWatermark } from '../letters/wordFormat.js';
import { buildDocumentDownloadFilename, sanitizeFilenamePart } from '../letters/smartNaming.js';
import {
  SIGNER_ROLE_OPTIONS,
  applySignatureModeToDocModel,
  buildSignerSelectionInfo,
  formatSignerNipLine,
  buildVerificationPayload,
  generateQrPngDataUrl,
  registerVerificationInCloud,
  updateCloudVerificationStatus
} from '../letters/verification.js';
import {
  openPrintSignatureChoiceModal,
  createSahkanProgressController,
  buildPrintQrBoxHtml,
  runSafeWindowPrint,
  normalizeMarginToCm,
  base64ToPdfBlob,
  printPdfBase64Direct,
  renderPdfBase64ToCanvasGallery,
  buildFrozenOutgoingVectorPdf
} from './printChoiceModal.js';
import { docModelToSmartPages, buildDocModelFromSmartPagesData, escapeHtmlText } from './smartWordCanvas.js';
import { DEFAULT_KOP_DATA_URL } from '../letters/defaultKop.js';
import {
  computePrintableDimsMm,
  normalizeQrPlacement,
  findPreferredSignatureQrPlacement,
  calibratePlacementFromDom,
  buildFloatingQrElementHtml,
  mountInteractiveFloatingQr,
  measureQrDomAnchor
} from './qrFloatingHelper.js';
import { renderQrVerificationView } from './verifyView.js';
import { smartSearchAndRank, matchesSmartQuery } from '../utils/smartSearch.js';
import {
  canApproveOrRejectAcc,
  canDeleteOutgoingItem,
  canRevokeOutgoingItem,
  canSignWithRole,
  getSelectableSignerRoles,
  resolveDefaultAllowedSignerRole
} from '../auth/permissions.js';
import {
  approveAccCloud,
  authorizeOutgoingCloud,
  blobToBase64,
  deleteOutgoingCloud,
  fetchOutgoingDetailCloud,
  getStoredAuthToken,
  recordOutgoingCloud,
  requestAccCloud,
  revokeOutgoingCloud,
  saveOutgoingPdfCloud,
  syncDriveCloud,
  updateOutgoingQrPlacementCloud
} from '../sync/workspaceClient.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';
import {
  AGENDA_MONTH_LABELS,
  filterLettersByPeriod,
  collectAvailableAgendaYears,
  formatPeriodLabel,
  exportOutgoingLettersCsv,
  buildPrintableAgendaHtml
} from '../letters/agenda.js';
import { uiIcon } from './icons.js';
import {
  loadPersistedViewMode,
  persistViewMode,
  buildViewModeToggleHtml,
  buildMiniatureDocumentThumbHtml,
  mountMiniThumbLifecycle
} from './documentThumbnailHelper.js';

const OUTGOING_VIEW_MODE_KEY = 'docbuilder_outgoing_view_mode';
let outgoingViewMode = loadPersistedViewMode(OUTGOING_VIEW_MODE_KEY, 'card');
let outgoingSearchQuery = '';
let outgoingTypeFilter = 'all';
let outgoingUnitFilter = 'all';
let outgoingMonthFilter = 'all';
let outgoingYearFilter = 'all';
let outgoingSortMode = 'seq_desc';
let showDeleteActions = false;
let activeAltDHandler = null;
const selectedOutgoingIds = new Set();

function resolveOutgoingUnitId(item = {}) {
  if (!item || typeof item !== 'object') return 'smk';
  const raw = String(
    item.unitId ||
    item.targetUnitId ||
    item.documentSnapshot?.targetUnitId ||
    item.verificationDetails?.unitId ||
    ''
  ).toLowerCase();
  if (raw === 'smp' || raw === 'smk') return raw;
  const hay = `${item.nomorSurat || ''} ${item.schoolName || ''} ${item.title || ''} ${item.signerName || ''}`;
  if (/SMPITA|SMP\s*IT|421\.2|Yangyang\s*Budiman|20279898/i.test(hay)) return 'smp';
  return 'smk';
}

function escapeHtml(str) {
  const div = document.createElement('div');
  div.textContent = str || '';
  return div.innerHTML;
}

const getOutgoingSearchFields = (item = {}) => [
  { value: item.recipientName || '', weight: 4.5, isPrimary: true },
  { value: item.title || '', weight: 4.2, isPrimary: true },
  { value: item.nomorSurat || '', weight: 3.0 },
  { value: item.perihal || '', weight: 2.6, isPrimary: true },
  { value: item.typeCode || '', weight: 2.0 },
  { value: item.signerName || '', weight: 1.6 },
  { value: `${item.unitId || ''} ${item.tanggalSurat || ''} ${item.summary || ''}`, weight: 1.2 }
];

function getFilteredAndSortedOutgoing() {
  const list = store.getOutgoingLetters();
  const q = outgoingSearchQuery.trim();

  const periodFiltered = filterLettersByPeriod(list, {
    month: outgoingMonthFilter,
    year: outgoingYearFilter,
    getDateValue: (item) => item.tanggalSurat || item.recordedAt
  });

  const baseFiltered = periodFiltered.filter(item => {
    if (outgoingTypeFilter !== 'all' && (item.typeCode || '').toUpperCase() !== outgoingTypeFilter) {
      return false;
    }
    if (outgoingUnitFilter !== 'all' && resolveOutgoingUnitId(item) !== outgoingUnitFilter) {
      return false;
    }
    return true;
  });

  if (q) {
    return smartSearchAndRank(baseFiltered, q, getOutgoingSearchFields).map(x => x.item);
  }

  return [...baseFiltered].sort((a, b) => {
    if (outgoingSortMode === 'seq_asc') {
      const yDiff = Number(a.year || 0) - Number(b.year || 0);
      return yDiff !== 0 ? yDiff : (Number(a.sequenceNumber) || 0) - (Number(b.sequenceNumber) || 0);
    }
    if (outgoingSortMode === 'recipient_asc') {
      return (a.recipientName || '').localeCompare(b.recipientName || '', 'id');
    }
    if (outgoingSortMode === 'title_asc') {
      return (a.title || '').localeCompare(b.title || '', 'id');
    }
    // Default: seq_desc (terbaru / nomor urut tertinggi)
    const yDiff = Number(b.year || 0) - Number(a.year || 0);
    return yDiff !== 0 ? yDiff : (Number(b.sequenceNumber) || 0) - (Number(a.sequenceNumber) || 0);
  });
}

export function renderOutgoingLettersView(container) {
  if (!container) return;
  const allOutgoing = store.getOutgoingLetters();
  const nextSeqInfo = store.getNextFormattedOutgoingNomor();
  const uniqueRecipients = new Set(
    allOutgoing
      .map(x => (x.recipientName || '').trim().toLowerCase())
      .filter(x => x && x !== '-')
  ).size;

  const now = new Date();
  const currentMonth = now.getMonth();
  const currentYear = now.getFullYear();
  const thisMonthCount = allOutgoing.filter(item => {
    const d = item.recordedAt ? new Date(item.recordedAt) : null;
    return d && !isNaN(d.getTime()) && d.getMonth() === currentMonth && d.getFullYear() === currentYear;
  }).length;

  const lastSeq = allOutgoing.length > 0
    ? Math.max(...allOutgoing.map(i => Number(i.sequenceNumber) || 0))
    : 0;

  const typeCodesInUse = Array.from(new Set(allOutgoing.map(i => (i.typeCode || '').toUpperCase()).filter(Boolean)));
  const yearsInUse = collectAvailableAgendaYears(allOutgoing, (item) => item.tanggalSurat || item.recordedAt);

  const OUT_SVG_TRAY = uiIcon('outboxTray', 24);
  const OUT_SVG_DOC = (size = 18) => uiIcon('docClean', size);
  const OUT_SVG_HASH = (size = 18) => uiIcon('hash', size);
  const OUT_SVG_CAL = (size = 18) => uiIcon('calendar', size);
  const OUT_SVG_USERS = (size = 18) => uiIcon('users', size);
  const OUT_SVG_SEARCH = uiIcon('search', 15);
  const OUT_SVG_LAYERS = uiIcon('layers', 14);

  container.innerHTML = `
    <div class="view-atmosphere">
      <div class="view-shell view-shell-fluid outgoing-view-container">

        <!-- HEADER DASHBOARD SURAT KELUAR -->
        <div class="view-page-header" style="margin-bottom: 18px;">
          <div class="view-header-lead">
            <div class="view-header-badge">${OUT_SVG_TRAY}</div>
            <div>
              <h2 class="view-title">
                <span>Buku Catatan &amp; Dashboard Surat Keluar</span>
                <span class="status-chip status-chip-amber">${uiIcon('lock', 12)}<span>Arsip Tetap (Tidak Bisa Diedit)</span></span>
              </h2>
              <p class="view-subtitle" style="max-width: 730px;">
                Daftar resmi surat yang telah diterbitkan dengan <strong>nomor surat tersusun berurutan</strong>. Catatan surat keluar terkunci permanen agar integritas nomor &amp; nama penerima terjaga. (Untuk menyimpan template/draf yang masih bisa diedit ulang, gunakan tab <strong>Gudang Surat</strong>).
              </p>
            </div>
          </div>

          <div class="view-header-actions">
            <button type="button" id="btn-out-export-csv" class="btn btn-sm btn-secondary" title="Unduh Buku Agenda Surat Keluar format Excel/CSV (sesuai filter periode)">
              ${uiIcon('spreadsheet', 13)}
              <span>Ekspor Excel/CSV</span>
            </button>
            <button type="button" id="btn-out-print-rekap" class="btn btn-sm btn-secondary" title="Cetak Rekap Buku Agenda Surat Keluar resmi">
              ${uiIcon('printer', 13)}
              <span>Cetak Rekap</span>
            </button>
            <button id="btn-go-canvas-new-out" class="btn btn-blue-cta" style="font-size: 13px; padding: 9px 16px; border-radius: 8px;">
              ${uiIcon('plus', 14)}
              <span>Buat &amp; Catat Surat Keluar Baru</span>
            </button>
          </div>
        </div>

        <!-- KARTU STATISTIK DASHBOARD -->
        <div class="kpi-grid-4">
          <div class="kpi-card accent-left-green">
            <div class="kpi-icon-box kpi-icon-green">${OUT_SVG_DOC(19)}</div>
            <div style="flex: 1; min-width: 0;">
              <div style="font-size: 12px; color: #475569; font-weight: 600;">Total Surat Keluar Tercatat</div>
              <div id="out-kpi-total" class="kpi-value" style="font-size: 26px; font-weight: 800; color: #0f172a; line-height: 1.2; margin-top: 3px;">${allOutgoing.length}</div>
              <div style="font-size: 11px; color: #64748b; margin-top: 3px;">Arsip resmi terkunci permanen</div>
            </div>
            <div class="kpi-watermark" style="color: #16a34a;">${OUT_SVG_DOC(48)}</div>
          </div>

          <div class="kpi-card accent-left-blue">
            <div class="kpi-icon-box kpi-icon-blue">${OUT_SVG_HASH(19)}</div>
            <div style="flex: 1; min-width: 0;">
              <div style="font-size: 12px; color: #475569; font-weight: 600;">Nomor Urut Tersusun</div>
              <div style="display: flex; align-items: center; gap: 7px; flex-wrap: wrap; margin-top: 3px;">
                <span id="out-kpi-last-seq" class="kpi-value" style="font-size: 24px; font-weight: 800; color: #0f172a; line-height: 1.2;">${lastSeq > 0 ? `#${String(lastSeq).padStart(3, '0')}` : '#000'}</span>
                <span id="out-kpi-next-seq" class="status-chip status-chip-green" style="font-size: 10.5px; padding: 2px 8px;">Berikutnya #${String(nextSeqInfo.sequenceNumber).padStart(3, '0')} &rsaquo;</span>
              </div>
              <div id="out-kpi-year" style="font-size: 11px; color: #64748b; margin-top: 3px;">Otomatis berurutan per tahun (${nextSeqInfo.year})</div>
            </div>
          </div>

          <div class="kpi-card accent-left-amber">
            <div class="kpi-icon-box kpi-icon-amber">${OUT_SVG_CAL(19)}</div>
            <div style="flex: 1; min-width: 0;">
              <div style="font-size: 12px; color: #475569; font-weight: 600;">Surat Keluar Bulan Ini</div>
              <div id="out-kpi-month" class="kpi-value" style="font-size: 26px; font-weight: 800; color: #b45309; line-height: 1.2; margin-top: 3px;">${thisMonthCount}</div>
              <div style="font-size: 11px; color: #64748b; margin-top: 3px;">Periode bulan berjalan</div>
            </div>
            <div class="kpi-watermark" style="color: #f59e0b;">${OUT_SVG_CAL(48)}</div>
          </div>

          <div class="kpi-card accent-left-purple">
            <div class="kpi-icon-box kpi-icon-purple">${OUT_SVG_USERS(19)}</div>
            <div style="flex: 1; min-width: 0;">
              <div style="font-size: 12px; color: #475569; font-weight: 600;">Atas Nama / Penerima Unik</div>
              <div id="out-kpi-recipients" class="kpi-value" style="font-size: 26px; font-weight: 800; color: #6d28d9; line-height: 1.2; margin-top: 3px;">${uniqueRecipients}</div>
              <div style="font-size: 11px; color: #64748b; margin-top: 3px;">Siswa, Guru, atau Instansi tujuan</div>
            </div>
            <div class="kpi-watermark" style="color: #8b5cf6;">${OUT_SVG_USERS(48)}</div>
          </div>
        </div>

        <!-- FILTER & PENCARIAN ATAS NAMA / JUDUL SURAT -->
        <div class="filter-bar-card">
          <div class="icon-input-wrap" style="flex: 1; min-width: 260px;">
            <span class="icon-input-leading" style="color:#64748b;">${OUT_SVG_SEARCH}</span>
            <input type="text" id="input-outgoing-search" class="icon-input-control"
              value="${escapeHtml(outgoingSearchQuery)}"
              placeholder="Cari atas nama seseorang, judul surat, nomor surat, atau perihal (mendukung typo)...">
          </div>
          <div class="icon-input-wrap" style="width: 175px;">
            <span class="icon-input-leading">${uiIcon('building', 14)}</span>
            <select id="select-outgoing-unit" class="icon-input-control" style="cursor: pointer;" title="Filter Sekolah (SMP / SMK)">
              <option value="all" ${outgoingUnitFilter === 'all' ? 'selected' : ''}>Semua Unit (SMP+SMK)</option>
              <option value="smk" ${outgoingUnitFilter === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari</option>
              <option value="smp" ${outgoingUnitFilter === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
            </select>
          </div>
          <div class="icon-input-wrap" style="width: 205px;">
            <span class="icon-input-leading">${OUT_SVG_LAYERS}</span>
            <select id="select-outgoing-type" class="icon-input-control" style="cursor: pointer;">
              <option value="all" ${outgoingTypeFilter === 'all' ? 'selected' : ''}>Semua Kode Surat</option>
              ${typeCodesInUse.map(code => {
                const label = LETTER_TYPE_CODES[code]?.label || code;
                return `<option value="${escapeHtml(code)}" ${outgoingTypeFilter === code ? 'selected' : ''}>${escapeHtml(label)}</option>`;
              }).join('')}
            </select>
          </div>
          <div class="icon-input-wrap filter-ctrl-sm">
            <span class="icon-input-leading">${OUT_SVG_CAL(14)}</span>
            <select id="select-outgoing-month" class="icon-input-control" style="cursor: pointer;">
              <option value="all" ${outgoingMonthFilter === 'all' ? 'selected' : ''}>Semua Bulan</option>
              ${AGENDA_MONTH_LABELS.map((mName, idx) => {
                const mVal = String(idx + 1).padStart(2, '0');
                return `<option value="${mVal}" ${outgoingMonthFilter === mVal ? 'selected' : ''}>${mName}</option>`;
              }).join('')}
            </select>
          </div>
          <div class="icon-input-wrap filter-ctrl-xs">
            <span class="icon-input-leading">${uiIcon('hash', 14)}</span>
            <select id="select-outgoing-year" class="icon-input-control" style="cursor: pointer;">
              <option value="all" ${outgoingYearFilter === 'all' ? 'selected' : ''}>Semua Tahun</option>
              ${yearsInUse.map(y => `<option value="${escapeHtml(y)}" ${outgoingYearFilter === y ? 'selected' : ''}>${escapeHtml(y)}</option>`).join('')}
            </select>
          </div>
          <div class="icon-input-wrap" style="width: 225px;">
            <span class="icon-input-leading">${uiIcon('sort', 14)}</span>
            <select id="select-outgoing-sort" class="icon-input-control" style="cursor: pointer;">
              <option value="seq_desc" ${outgoingSortMode === 'seq_desc' ? 'selected' : ''}>Urut: No. Terbaru (Terbesar)</option>
              <option value="seq_asc" ${outgoingSortMode === 'seq_asc' ? 'selected' : ''}>Urut: No. Awal (001 → ...)</option>
              <option value="recipient_asc" ${outgoingSortMode === 'recipient_asc' ? 'selected' : ''}>Urut: Atas Nama (A - Z)</option>
              <option value="title_asc" ${outgoingSortMode === 'title_asc' ? 'selected' : ''}>Urut: Judul Surat (A - Z)</option>
            </select>
          </div>
        </div>

        <!-- BANNER MODE HAPUS (HANYA MUNCUL KETIKA SHORTCUT ALT+D DIAKTIFKAN) -->
        <div id="outgoing-delete-mode-banner" class="${showDeleteActions ? '' : 'hidden'}" style="background: #fef2f2; border: 1px solid #fecaca; color: #991b1b; border-radius: 10px; padding: 10px 16px; margin-bottom: 14px; display: flex; justify-content: space-between; align-items: center; gap: 10px; font-size: 12.5px;">
          <div style="display:inline-flex;align-items:center;gap:7px;">
            ${uiIcon('alertTriangle', 15)}
            <span><strong>Mode Hapus Surat Keluar Aktif:</strong> Tombol eksekusi <b>Hapus</b> kini ditampilkan pada setiap baris daftar Surat Keluar.</span>
          </div>
          <button type="button" id="btn-exit-delete-mode" class="btn btn-sm btn-secondary" style="border-color: #fca5a5; color: #991b1b;">Sembunyikan Tombol Hapus (Alt+D)</button>
        </div>

        <!-- BAR AKSI MASSAL (BULK ACTIONS) SURAT KELUAR -->
        <div id="out-bulk-action-bar" class="hidden" style="background:#eff6ff;border:1px solid #bfdbfe;border-radius:10px;padding:10px 14px;margin-bottom:12px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
          <div style="display:flex;align-items:center;gap:10px;font-size:13px;font-weight:700;color:#1e3a8a;">
            <span id="out-bulk-count-badge" class="status-chip status-chip-blue" style="font-size:12px;">0 dipilih</span>
            <span>Aksi Massal Surat Terpilih:</span>
          </div>
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <button type="button" id="btn-out-bulk-zip-pdf" class="btn btn-sm btn-primary" title="Unduh semua surat terpilih menjadi satu file ZIP berisi PDF Vektor">
              ${uiIcon('filePdf', 13)}<span>Unduh ZIP PDF Sekaligus</span>
            </button>
            <button type="button" id="btn-out-bulk-drive" class="btn btn-sm btn-success" title="Arsipkan semua surat terpilih ke Google Drive sekolah sekaligus">
              ${uiIcon('folder', 13)}<span>Arsip ke Google Drive Sekaligus</span>
            </button>
            <button type="button" id="btn-out-bulk-clear" class="btn btn-sm btn-secondary">Batal Pilih</button>
          </div>
        </div>

        <!-- BAR MODE TAMPILAN & RINGKASAN DAFTAR SURAT KELUAR -->
        <div class="doc-view-toolbar-row outgoing-view-toolbar">
          <div class="doc-view-toolbar-left">
            <span id="out-visible-count-pill" class="doc-view-count-pill">Menampilkan ${allOutgoing.length} surat keluar</span>
            <label id="out-card-selectall-wrap" class="doc-vault-card-selectall ${outgoingViewMode === 'card' && allOutgoing.length > 0 ? '' : 'hidden'}">
              <input type="checkbox" id="chk-out-card-select-all">
              <span>Pilih Semua</span>
            </label>
          </div>
          <div class="doc-view-toolbar-right">
            ${buildViewModeToggleHtml({ activeMode: outgoingViewMode, attrName: 'data-out-view' })}
          </div>
        </div>

        <!-- DAFTAR SURAT KELUAR (KARTU PRATINJAU / TABEL LIST / EMPTY STATE) -->
        <div id="outgoing-list-area"></div>

      </div>
    </div>

    <!-- MODAL KONFIRMASI HAPUS SURAT KELUAR -->
    <div id="modal-confirm-delete-out" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 440px; width: 92%;">
        <div class="modal-header" style="display: flex; justify-content: space-between; align-items: center; padding-bottom: 10px; border-bottom: 1px solid #e2e8f0;">
          <h3 style="margin: 0; font-size: 16px; color: #b91c1c;">${uiIcon('trash', 16)}<span>Konfirmasi Hapus Surat Keluar</span></h3>
          <button type="button" id="btn-close-del-out-modal" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div style="padding: 14px 0; font-size: 13px; color: #334155;">
          <p style="margin: 0 0 10px 0;">Anda yakin ingin menghapus catatan Surat Keluar berikut dari daftar arsip?</p>
          <div id="del-out-detail-box" style="background: #fef2f2; border: 1px solid #fecaca; border-radius: 6px; padding: 10px 12px; font-size: 12.5px; color: #7f1d1d;"></div>
        </div>
        <div style="display: flex; justify-content: flex-end; gap: 8px; border-top: 1px solid #e2e8f0; padding-top: 12px;">
          <button type="button" id="btn-cancel-del-out" class="btn btn-secondary">Batal</button>
          <button type="button" id="btn-confirm-del-out" class="btn btn-danger" style="font-weight: 700;">${uiIcon('trash', 13)}<span>Eksekusi Hapus</span></button>
        </div>
      </div>
    </div>

    <!-- MODAL PRATINJAU READ-ONLY SURAT KELUAR -->
    <div id="modal-outgoing-preview" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 1180px; width: 96vw; height: 94vh; max-height: 94vh; padding: 14px 18px; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; padding-bottom: 10px; border-bottom: 1px solid #e2e8f0; flex-shrink: 0;">
          <div style="flex: 1; min-width: 0;">
            <h3 id="modal-out-title" style="margin: 0; font-size: 16px; color: #0f172a; line-height: 1.35; overflow-wrap: anywhere; word-break: break-word;">Pratinjau Surat Keluar</h3>
            <div id="modal-out-subtitle" style="font-size: 12px; color: #64748b; margin-top: 3px; line-height: 1.4; overflow-wrap: anywhere; word-break: break-word;"></div>
          </div>
          <button type="button" id="btn-close-out-modal" class="btn btn-sm btn-secondary" style="flex-shrink: 0;">${uiIcon('x', 13)}<span>Tutup</span></button>
        </div>
        <div id="out-qr-edit-toolbar" class="hidden" style="margin-top:8px;padding:8px 12px;border-radius:8px;background:#eff6ff;border:1px solid #bfdbfe;display:flex;flex-direction:column;gap:8px;flex-shrink:0;">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
            <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;font-size:12px;color:#1e3a8a;">
              ${uiIcon('qrCode', 14)}
              <span><strong>Mode Atur Posisi QR &amp; Tata Letak:</strong> Seret QR atau atur jarak blok teks (isi kata/angka tetap terkunci permanen).</span>
            </div>
            <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
              <button type="button" id="btn-out-qr-expand-ttd" class="btn btn-sm btn-secondary" title="Otomatis beri jarak ruang TTD secukupnya agar barcode tidak menimpa tulisan Kepala Sekolah atau Nama">${uiIcon('layoutTemplate', 12)}<span>Auto-Ruang TTD</span></button>
              <button type="button" id="btn-out-qr-auto" class="btn btn-sm btn-secondary" title="Otomatis paskan posisi QR di celah TTD pejabat">${uiIcon('wand', 12)}<span>Auto-Paskan</span></button>
              <button type="button" id="btn-out-layout-adjust" class="btn btn-sm btn-secondary" title="Klik teks/paragraf/TTD untuk menggeser jarak &amp; rata teks tanpa bisa menambah atau menghapus huruf">${uiIcon('sliders', 12)}<span>Atur Posisi Teks</span></button>
              <select id="sel-out-qr-size" class="form-control" style="height:28px;font-size:11.5px;padding:0 8px;width:auto;" title="Ukuran Barcode QR">
                <option value="60">Ekstra Kecil (60px)</option>
                <option value="76">Kecil (76px)</option>
                <option value="94">Standar (94px)</option>
                <option value="110">Besar (110px)</option>
              </select>
              <select id="sel-out-qr-layer" class="form-control" style="height:28px;font-size:11.5px;padding:0 8px;width:auto;" title="Lapisan QR terhadap teks">
                <option value="front">Depan Teks</option>
                <option value="behind">Belakang Teks</option>
              </select>
              <label style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;color:#1e293b;cursor:pointer;padding:0 4px;">
                <input type="checkbox" id="chk-out-qr-caption" checked>
                <span>Label Bawah</span>
              </label>
              <button type="button" id="btn-out-qr-cancel" class="btn btn-sm btn-secondary">Batal</button>
              <button type="button" id="btn-out-qr-save" class="btn btn-sm btn-success" style="font-weight:700;">${uiIcon('check', 13)}<span>Simpan Tata Letak &amp; QR</span></button>
            </div>
          </div>
          <div id="out-layout-block-bar" class="hidden" style="padding:6px 10px;border-radius:6px;background:#ffffff;border:1px solid #cbd5e1;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;font-size:11.5px;">
            <span id="out-layout-selected-label" style="font-weight:600;color:#334155;">Klik bagian teks / paragraf / blok TTD di surat untuk mengatur posisinya (anti-ubah isi).</span>
            <div style="display:flex;align-items:center;gap:4px;flex-wrap:wrap;">
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="up" title="Kurangi jarak atas (-6px)">&uarr; Rapatkan</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="down" title="Tambah jarak atas (+6px)">&darr; Turunkan</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="left" title="Geser ke kiri (-12px)">&larr; Kiri</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="right" title="Geser ke kanan (+12px)">&rarr; Kanan</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="align-left" title="Rata Kiri">Rata Kiri</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="align-center" title="Rata Tengah">Tengah</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="align-right" title="Rata Kanan">Rata Kanan</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="align-justify" title="Rata Kanan-Kiri">Justify</button>
              <button type="button" class="btn btn-sm btn-secondary" data-out-layout-act="reset" style="color:#b91c1c;" title="Kembalikan tata letak ke posisi awal">Reset</button>
            </div>
          </div>
        </div>
        <div id="modal-out-body" style="flex: 1; min-height: 0; min-width: 0; overflow: auto; padding: 16px; background: #e2e8f0; border-radius: 8px; margin: 10px 0;"></div>
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; padding-top: 8px; border-top: 1px solid #e2e8f0; flex-shrink: 0;">
          <span style="font-size: 11.5px; color: #b91c1c; font-weight: 600; display:inline-flex; align-items:center; gap:5px;">
            ${uiIcon('lock', 12)}
            <span>Arsip Surat Keluar ini terkunci dan tidak dapat diedit.</span>
          </span>
          <div style="display: flex; gap: 8px; flex-wrap: wrap;">
            <button type="button" id="btn-modal-out-edit-qr" class="btn btn-sm btn-primary hidden" title="Sesuaikan posisi atau ukuran Barcode QR tanpa mengubah isi surat">${uiIcon('qrCode', 13)}<span>Atur Posisi QR</span></button>
            <button type="button" id="btn-modal-out-clone" class="btn btn-sm btn-secondary">${uiIcon('copy', 13)}<span>Salin jadi Draf Baru</span></button>
            <button type="button" id="btn-modal-out-print" class="btn btn-sm btn-secondary">${uiIcon('printer', 13)}<span>Cetak</span></button>
            <button type="button" id="btn-modal-out-pdf" class="btn btn-sm btn-secondary">${uiIcon('filePdf', 13)}<span>Unduh PDF</span></button>
            <button type="button" id="btn-modal-out-download" class="btn btn-sm btn-success">${uiIcon('download', 13)}<span>Unduh .docx</span></button>
          </div>
        </div>
      </div>
    </div>

    <!-- MODAL PENGESAHAN QR & DETAIL SCAN SURAT KELUAR -->
    <div id="modal-outgoing-qr" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 600px; width: 94%; max-height: 90vh; display: flex; flex-direction: column;">
        <div class="modal-header" style="display: flex; justify-content: space-between; align-items: center; padding-bottom: 10px; border-bottom: 1px solid #e2e8f0;">
          <div>
            <h3 style="margin: 0; font-size: 16px; color: #0f172a;">${uiIcon('qrCode', 16)}<span>Barcode QR &amp; Status Pengesahan Surat</span></h3>
            <div id="qr-modal-subtitle" style="font-size: 12px; color: #64748b; margin-top: 2px;"></div>
          </div>
          <button type="button" id="btn-close-qr-modal" class="btn btn-sm btn-secondary">${uiIcon('x', 13)}<span>Tutup</span></button>
        </div>
        <div id="qr-modal-body" style="flex: 1; overflow-y: auto; padding: 14px 2px;"></div>
      </div>
    </div>

    <!-- MODAL PRATINJAU HALAMAN SCAN PUBLIK -->
    <div id="modal-outgoing-verify-preview" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 720px; width: 95%; max-height: 92vh; display: flex; flex-direction: column; padding: 14px;">
        <div class="modal-header" style="display: flex; justify-content: space-between; align-items: center; padding-bottom: 10px; border-bottom: 1px solid #e2e8f0;">
          <h3 style="margin: 0; font-size: 15px; color: #0f172a;">${uiIcon('search', 15)}<span>Simulasi Tampilan Saat Barcode QR Dipindai HP</span></h3>
          <button type="button" id="btn-close-verify-preview" class="btn btn-sm btn-secondary">${uiIcon('x', 13)}<span>Tutup</span></button>
        </div>
        <div id="verify-preview-mount" style="flex: 1; overflow-y: auto; padding-top: 12px;"></div>
      </div>
    </div>
  `;

  updateOutgoingListInPlace(container);
  bindOutgoingEvents(container);

  if (typeof window !== 'undefined') {
    if (container.__outgoingLiveSyncHandler) {
      window.removeEventListener('docbuilder:outgoing-updated', container.__outgoingLiveSyncHandler);
    }
    const onOutgoingLiveSync = () => {
      if (!document.body.contains(container) || !container.querySelector('#outgoing-list-area')) {
        window.removeEventListener('docbuilder:outgoing-updated', onOutgoingLiveSync);
        return;
      }
      updateOutgoingListInPlace(container);
    };
    container.__outgoingLiveSyncHandler = onOutgoingLiveSync;
    window.addEventListener('docbuilder:outgoing-updated', onOutgoingLiveSync);
  }
}

function updateOutgoingDashboardKpis(container) {
  const allOutgoing = store.getOutgoingLetters();
  const nextSeqInfo = store.getNextFormattedOutgoingNomor();
  const uniqueRecipients = new Set(
    allOutgoing
      .map(x => (x.recipientName || '').trim().toLowerCase())
      .filter(x => x && x !== '-')
  ).size;
  const now = new Date();
  const currentMonth = now.getMonth();
  const currentYear = now.getFullYear();
  const thisMonthCount = allOutgoing.filter(item => {
    const d = item.recordedAt ? new Date(item.recordedAt) : null;
    return d && !isNaN(d.getTime()) && d.getMonth() === currentMonth && d.getFullYear() === currentYear;
  }).length;
  const lastSeq = allOutgoing.length > 0
    ? Math.max(...allOutgoing.map(i => Number(i.sequenceNumber) || 0))
    : 0;

  const elTotal = container.querySelector('#out-kpi-total');
  const elLastSeq = container.querySelector('#out-kpi-last-seq');
  const elNextSeq = container.querySelector('#out-kpi-next-seq');
  const elYear = container.querySelector('#out-kpi-year');
  const elMonth = container.querySelector('#out-kpi-month');
  const elRecipients = container.querySelector('#out-kpi-recipients');

  if (elTotal) elTotal.textContent = String(allOutgoing.length);
  if (elLastSeq) elLastSeq.textContent = lastSeq > 0 ? `#${String(lastSeq).padStart(3, '0')}` : '#000';
  if (elNextSeq) elNextSeq.textContent = `Berikutnya #${String(nextSeqInfo.sequenceNumber).padStart(3, '0')} ›`;
  if (elYear) elYear.textContent = `Otomatis berurutan per tahun (${nextSeqInfo.year})`;
  if (elMonth) elMonth.textContent = String(thisMonthCount);
  if (elRecipients) elRecipients.textContent = String(uniqueRecipients);

  const typeSelect = container.querySelector('#select-outgoing-type');
  if (typeSelect) {
    const typeCodesInUse = Array.from(new Set(allOutgoing.map(i => (i.typeCode || '').toUpperCase()).filter(Boolean)));
    const curTypeVal = outgoingTypeFilter;
    typeSelect.innerHTML = `<option value="all" ${curTypeVal === 'all' ? 'selected' : ''}>Semua Kode Surat</option>${typeCodesInUse.map(code => {
      const label = LETTER_TYPE_CODES[code]?.label || code;
      return `<option value="${escapeHtml(code)}" ${curTypeVal === code ? 'selected' : ''}>${escapeHtml(label)}</option>`;
    }).join('')}`;
  }
  const yearSelect = container.querySelector('#select-outgoing-year');
  if (yearSelect) {
    const yearsInUse = collectAvailableAgendaYears(allOutgoing, (item) => item.tanggalSurat || item.recordedAt);
    const curYearVal = outgoingYearFilter;
    yearSelect.innerHTML = `<option value="all" ${curYearVal === 'all' ? 'selected' : ''}>Semua Tahun</option>${yearsInUse.map(y => `<option value="${escapeHtml(y)}" ${curYearVal === y ? 'selected' : ''}>${escapeHtml(y)}</option>`).join('')}`;
  }
}

function updateOutgoingListInPlace(container) {
  updateOutgoingDashboardKpis(container);
  const listArea = container.querySelector('#outgoing-list-area');
  if (!listArea) return;

  const items = getFilteredAndSortedOutgoing();

  if (items.length === 0) {
    listArea.innerHTML = `
      <div class="empty-illustration-card">
        <div style="display: inline-block; margin-bottom: 12px;">
          <svg width="160" height="96" viewBox="0 0 160 96" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
            <ellipse cx="80" cy="64" rx="68" ry="22" fill="#e6f4ec"/>
            <rect x="44" y="16" width="60" height="62" rx="8" fill="#ffffff" stroke="#1e293b" stroke-width="2.2"/>
            <line x1="56" y1="30" x2="92" y2="30" stroke="#94a3b8" stroke-width="3" stroke-linecap="round"/>
            <line x1="56" y1="40" x2="86" y2="40" stroke="#cbd5e1" stroke-width="3" stroke-linecap="round"/>
            <line x1="56" y1="50" x2="78" y2="50" stroke="#cbd5e1" stroke-width="3" stroke-linecap="round"/>
            <line x1="56" y1="60" x2="70" y2="60" stroke="#cbd5e1" stroke-width="3" stroke-linecap="round"/>
            <path d="M84 58L118 42L106 76L98 63L84 58Z" fill="#156c3b" stroke="#0f172a" stroke-width="2" stroke-linejoin="round"/>
            <line x1="98" y1="63" x2="118" y2="42" stroke="#dcfce7" stroke-width="1.8" stroke-linecap="round"/>
            <line x1="120" y1="26" x2="124" y2="18" stroke="#156c3b" stroke-width="2" stroke-linecap="round"/>
            <line x1="127" y1="32" x2="133" y2="27" stroke="#156c3b" stroke-width="2" stroke-linecap="round"/>
            <line x1="128" y1="40" x2="136" y2="39" stroke="#156c3b" stroke-width="2" stroke-linecap="round"/>
          </svg>
        </div>
        <div style="font-size: 19px; font-weight: 800; color: #0f172a; margin-bottom: 8px;">
          ${outgoingSearchQuery ? 'Tidak Ada Surat Keluar yang Cocok' : 'Belum Ada Catatan Surat Keluar'}
        </div>
        <div style="font-size: 13px; color: #475569; max-width: 540px; margin: 0 auto; line-height: 1.7;">
          ${outgoingSearchQuery
            ? 'Coba kata kunci nama penerima, judul surat, atau nomor surat lainnya.'
            : 'Buat surat di Lembar Kerja, lalu klik tombol <span style="display:inline-block; background:#dcfce7; color:#15803d; font-weight:700; padding:1px 9px; border-radius:6px; margin:0 2px;">“Catat Surat Keluar”</span> di ribbon untuk mengunci arsip &amp; menyusun nomor urut surat secara resmi.'}
        </div>
      </div>
    `;
    return;
  }

  const visibleIdSet = new Set(items.map(i => i.id));
  for (const id of [...selectedOutgoingIds]) {
    if (!visibleIdSet.has(id)) selectedOutgoingIds.delete(id);
  }
  const bulkBar = container.querySelector('#out-bulk-action-bar');
  const bulkCountEl = container.querySelector('#out-bulk-count-badge');
  const syncBulkBarUi = () => {
    const count = selectedOutgoingIds.size;
    if (bulkBar) bulkBar.classList.toggle('hidden', count === 0);
    if (bulkCountEl) bulkCountEl.textContent = `${count} surat dipilih`;
  };
  syncBulkBarUi();

  const countPill = container.querySelector('#out-visible-count-pill');
  if (countPill) {
    countPill.textContent = `Menampilkan ${items.length} surat keluar`;
  }
  const cardSelectAllWrap = container.querySelector('#out-card-selectall-wrap');
  const cardSelectAllChk = container.querySelector('#chk-out-card-select-all');
  const allChecked = items.length > 0 && items.every(i => selectedOutgoingIds.has(i.id));
  if (cardSelectAllWrap) {
    cardSelectAllWrap.classList.toggle('hidden', outgoingViewMode !== 'card' || items.length === 0);
  }
  if (cardSelectAllChk) {
    cardSelectAllChk.checked = allChecked;
  }

  const stAuth = store.getState();
  const canApprove = canApproveOrRejectAcc(stAuth.authUser);
  const canDelete = canDeleteOutgoingItem(stAuth.authUser, stAuth.authPermissions);

  const buildOutgoingItemViewModel = (item) => {
    const isSah = item.verificationStatus === 'sah' || item.isVerifiedSah;
    const isRevoked = item.verificationStatus === 'revoked';
    const isPendingAcc = item.verificationStatus === 'pending_acc' || item.accStatus === 'pending';
    const isRejected = item.verificationStatus === 'rejected';
    const roleBadge = item.signerRole === 'tata_usaha'
      ? 'a.n. TU'
      : item.signerRole === 'kepsek_dan_tu'
      ? 'a.n. Kepsek & TU'
      : 'a.n. Kepala Sekolah';
    const resolvedUnit = resolveOutgoingUnitId(item);
    const unitLabel = resolvedUnit.toUpperCase();
    const mmCountLabel = Number(item.mergeCount) || Number(item.snapshotPageCount) || (Array.isArray(item.mailMergeVerifications) ? item.mailMergeVerifications.length : 0) || (Array.isArray(item.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages.length : 0);
    const isCombinedSah = Boolean(item.isCombinedMailMerge && isSah && !isRevoked);
    const statusChipHtml = isRevoked
      ? `<span class="status-chip" style="background:#fee2e2;color:#b91c1c;font-size:10px;padding:2px 7px;">${uiIcon('ban', 11)}<span>Dicabut</span></span>`
      : isPendingAcc
      ? '<span class="status-chip acc-row-pending-chip"><span class="acc-live-spinner acc-spinner-sm"></span> Menunggu ACC Kepsek</span>'
      : isRejected
      ? `<span class="status-chip" style="background:#fee2e2;color:#b91c1c;font-size:10px;padding:2px 7px;" title="${escapeHtml(item.rejectedReason || '')}">${uiIcon('xCircle', 11)}<span>Ditolak Kepsek</span></span>`
      : isCombinedSah
      ? `<span class="status-chip" style="background:#dcfce7;color:#15803d;font-size:10px;padding:2px 7px;">${uiIcon('check', 11)}<span>SAH ${mmCountLabel ? `(${mmCountLabel} Hal) • ` : ''}${escapeHtml(roleBadge)}</span></span>`
      : isSah
      ? `<span class="status-chip" style="background:#dcfce7;color:#15803d;font-size:10px;padding:2px 7px;">${uiIcon('check', 11)}<span>SAH (${escapeHtml(roleBadge)})</span></span>`
      : '<span class="status-chip" style="background:#f1f5f9;color:#475569;font-size:10px;padding:2px 7px;">Manual (Belum SAH)</span>';
    const cloudChipHtml = item.pendingCloudSync
      ? `<button type="button" class="status-chip btn-out-sync-server" data-id="${escapeHtml(item.id)}" style="background:#fef2f2;color:#b91c1c;border:1px solid #fca5a5;font-size:10px;padding:2px 7px;cursor:pointer;" title="${escapeHtml(item.cloudSyncError || 'Gagal sinkron ke server — klik untuk unggah ulang ke Cloud')}">${uiIcon('alertTriangle', 11)}<span>Belum di Server (Klik Sync)</span></button>`
      : (isSah && !isRevoked
        ? (item.cloudSynced
            ? `<span class="status-chip" style="background:#eff6ff;color:#1d4ed8;font-size:10px;padding:2px 6px;" title="Tersinkron ke server & verifikasi publik Netlify">${uiIcon('cloudCheck', 11)}<span>Online</span></span>`
            : `<span class="status-chip" style="background:#fef3c7;color:#b45309;font-size:10px;padding:2px 6px;" title="Belum tersinkron ke cloud; klik QR untuk Sync">${uiIcon('alertTriangle', 11)}<span>Lokal</span></span>`)
        : '');
    const driveLink = item.drivePdfUrl || item.driveDocxUrl || item.driveJsonUrl || '';
    const driveChipHtml = item.driveSynced && driveLink
      ? `<a href="${escapeHtml(driveLink)}" target="_blank" rel="noopener" class="status-chip" style="background:#ecfdf5;color:#15803d;font-size:10px;padding:2px 6px;text-decoration:none;" title="Buka arsip file di Google Drive">${uiIcon('folder', 11)}<span>Drive</span>${uiIcon('externalLink', 10)}</a>`
      : '';
    const formatChipHtml = (item.hasArchivedPdf || item.archiveFormat === 'pdf')
      ? `<span class="status-chip" style="background:#eef2ff;color:#4338ca;font-size:10px;padding:2px 6px;" title="Arsip dikunci dalam bentuk PDF Vektor 1:1 (Anti-Rusak)">${uiIcon('filePdf', 10)}<span>PDF 1:1</span></span>`
      : `<span class="status-chip" style="background:#f8fafc;color:#475569;border:1px solid #e2e8f0;font-size:10px;padding:2px 6px;" title="Tersimpan sebagai Dokumen Word (.docx) &amp; Draf"><span>.docx</span></span>`;
    const mmQrCount = Array.isArray(item.mailMergeVerifications) ? item.mailMergeVerifications.length : 0;
    const qrBtnLabel = isPendingAcc
      ? (canApprove ? `${uiIcon('checkCircle', 12)}<span>ACC</span>` : `${uiIcon('clock', 12)}<span>ACC</span>`)
      : isCombinedSah
      ? `${uiIcon('qrCode', 12)}<span>${mmQrCount ? `${mmQrCount} QR` : 'Info SAH'}</span>`
      : (isSah && !isRevoked ? `${uiIcon('qrCode', 12)}<span>QR</span>` : `${uiIcon('shieldCheck', 12)}<span>Sahkan</span>`);
    return {
      isSah,
      isRevoked,
      isPendingAcc,
      isRejected,
      unitLabel,
      statusChipHtml,
      cloudChipHtml,
      driveChipHtml,
      formatChipHtml,
      qrBtnLabel
    };
  };

  if (outgoingViewMode === 'card') {
    listArea.innerHTML = `
      <div class="doc-preview-cards-grid outgoing-cards-grid">
        ${items.map(item => {
          const vm = buildOutgoingItemViewModel(item);
          const isChecked = selectedOutgoingIds.has(item.id);
          const miniSpec = buildOutgoingMiniThumbSpec(item);
          const miniThumbHtml = buildMiniatureDocumentThumbHtml({
            ...miniSpec,
            docId: item.id,
            titleAttr: `Klik untuk pratinjau penuh 1:1: ${item.title || 'Surat Keluar'}`
          });
          return `
            <article class="doc-gallery-card outgoing-gallery-card ${vm.isPendingAcc ? 'is-pending-acc-card' : ''} ${isChecked ? 'is-selected' : ''}" data-card-id="${escapeHtml(item.id)}">
              <div class="doc-gallery-card-media">
                <label class="doc-gallery-check-pill" title="Pilih surat ${escapeHtml(item.nomorSurat || '')}">
                  <input type="checkbox" class="chk-out-row" data-id="${escapeHtml(item.id)}" ${isChecked ? 'checked' : ''} aria-label="Pilih surat ${escapeHtml(item.nomorSurat)}">
                </label>
                <div class="doc-gallery-top-badges">
                  <span class="status-chip status-chip-blue" style="font-size:10px;padding:1px 6px;">#${String(item.sequenceNumber || 0).padStart(3, '0')}</span>
                  <span class="status-chip ${vm.unitLabel === 'SMP' ? 'status-chip-blue' : 'status-chip-green'}" style="font-size:10px;padding:1px 6px;">${escapeHtml(vm.unitLabel)}</span>
                </div>
                <div class="btn-out-view doc-card-thumb-trigger" data-id="${escapeHtml(item.id)}" role="button" tabindex="0" aria-label="Pratinjau surat ${escapeHtml(item.title || '')}">
                  ${miniThumbHtml}
                </div>
              </div>

              <div class="doc-gallery-card-body">
                <h3 class="doc-gallery-card-title" title="${escapeHtml(item.title || '')}">${escapeHtml(item.title || '-')}</h3>
                <div class="doc-gallery-card-nomor" title="${escapeHtml(item.nomorSurat || '')}">${escapeHtml(item.nomorSurat || '-')}</div>
                <div class="doc-gallery-card-meta">
                  <span class="doc-gallery-meta-item" title="${escapeHtml(item.recipientName || '-')}">${uiIcon('user', 11)}<span>${escapeHtml(item.recipientName || '-')}</span></span>
                  <span class="doc-gallery-meta-item">${uiIcon('calendar', 11)}<span>${escapeHtml(item.tanggalSurat || '-')}</span></span>
                </div>
                <div class="doc-gallery-card-chips">
                  ${vm.statusChipHtml}
                  ${vm.formatChipHtml}
                  ${vm.cloudChipHtml}
                  ${vm.driveChipHtml}
                </div>
              </div>

              <div class="doc-gallery-card-actions">
                <button type="button" class="btn btn-sm btn-primary btn-out-view" data-id="${escapeHtml(item.id)}" title="Lihat pratinjau penuh 1:1" style="flex:1;min-width:74px;">${uiIcon('eye', 13)}<span>Lihat</span></button>
                <button type="button" class="btn btn-sm ${vm.isPendingAcc && canApprove ? 'btn-primary acc-glow-btn' : 'btn-secondary'} btn-out-qr" data-id="${escapeHtml(item.id)}" title="Kelola Pengesahan SAH &amp; Barcode QR">${vm.qrBtnLabel}</button>
                <button type="button" class="btn btn-sm btn-secondary btn-square-sm btn-out-print" data-id="${escapeHtml(item.id)}" title="Cetak Surat">${uiIcon('printer', 13)}</button>
                <button type="button" class="btn btn-sm btn-secondary btn-square-sm btn-out-pdf" data-id="${escapeHtml(item.id)}" title="${item.isCombinedMailMerge ? 'Unduh Mail Merge ke PDF / ZIP' : 'Unduh PDF resmi'}">${uiIcon('filePdf', 13)}</button>
                <button type="button" class="btn btn-sm btn-success btn-square-sm btn-out-download" data-id="${escapeHtml(item.id)}" title="Unduh .docx resmi">${uiIcon('download', 13)}</button>
                <button type="button" class="btn btn-sm btn-secondary btn-square-sm btn-out-clone" data-id="${escapeHtml(item.id)}" title="Salin jadi Draf Baru di Word Pro">${uiIcon('copy', 13)}</button>
                ${showDeleteActions && canDelete ? `<button type="button" class="btn btn-sm btn-danger btn-square-sm btn-out-delete" data-id="${escapeHtml(item.id)}" title="Hapus data Surat Keluar ini">${uiIcon('trash', 13)}</button>` : ''}
              </div>
            </article>
          `;
        }).join('')}
      </div>
    `;

    bindOutgoingRowActions(container);
    mountMiniThumbLifecycle(listArea, {
      renderFreshThumbHtml: (hydratedItem) => {
        const spec = buildOutgoingMiniThumbSpec(hydratedItem);
        return {
          html: spec.renderedHtml,
          sheetW: spec.paperSize === 'f4' ? (spec.orientation === 'landscape' ? 330 : 215) : (spec.orientation === 'landscape' ? 297 : 210),
          sheetH: spec.paperSize === 'f4' ? (spec.orientation === 'landscape' ? 215 : 330) : (spec.orientation === 'landscape' ? 210 : 297)
        };
      },
      hydrateItem: async (id) => {
        const base = store.getOutgoingLetters().find(x => x.id === id);
        if (!base) return null;
        return ensureOutgoingSnapshotLoaded(base);
      },
      onCalibrateQr: (root, singleItem) => {
        if (singleItem) {
          calibrateMiniCardQrStage(root, singleItem);
          return;
        }
        root.querySelectorAll('.doc-mini-thumb-stage').forEach((st) => {
          const id = st.dataset.miniDocId;
          const matched = items.find(x => x.id === id);
          if (matched) calibrateMiniCardQrStage(st, matched);
        });
      }
    });
    return;
  }

  listArea.innerHTML = `
    <div class="ui-card" style="padding: 0; overflow: hidden;">
      <div class="responsive-table-wrap">
        <table class="enterprise-table responsive-data-table outgoing-list-table">
          <thead>
            <tr>
              <th style="width: 36px; text-align: center;">
                <input type="checkbox" id="chk-out-select-all" title="Pilih semua surat yang tampil" ${allChecked ? 'checked' : ''} style="width:15px;height:15px;cursor:pointer;">
              </th>
              <th style="width: 7%; min-width: 72px;">Urut</th>
              <th style="width: 21%; min-width: 185px;">Nomor &amp; Status Surat</th>
              <th style="width: 27%; min-width: 210px;">Judul &amp; Keperluan Surat</th>
              <th style="width: 16%; min-width: 145px;">Atas Nama / Pihak</th>
              <th style="width: 14%; min-width: 130px;">Tanggal &amp; Pejabat</th>
              <th style="width: 13%; min-width: 185px; text-align: right;">
                <span style="display:inline-flex;align-items:center;justify-content:flex-end;gap:4px;"><span>Aksi (Terkunci</span>${uiIcon('lock', 11)}<span>)</span></span>
              </th>
            </tr>
          </thead>
          <tbody>
            ${items.map(item => {
              const vm = buildOutgoingItemViewModel(item);
              return `
              <tr class="outgoing-row ${vm.isPendingAcc ? 'is-pending-acc-row' : ''}">
                <td data-label="Pilih" style="text-align: center;">
                  <input type="checkbox" class="chk-out-row" data-id="${escapeHtml(item.id)}" ${selectedOutgoingIds.has(item.id) ? 'checked' : ''} style="width:15px;height:15px;cursor:pointer;" aria-label="Pilih surat ${escapeHtml(item.nomorSurat)}">
                </td>
                <td data-label="Urut" style="font-weight: 700; color: #2563EB; font-variant-numeric: tabular-nums;">
                  <div class="td-value-stack">
                    <span>#${String(item.sequenceNumber || 0).padStart(3, '0')}</span>
                    <div style="display:flex;gap:4px;flex-wrap:wrap;margin-top:4px;">
                      <span class="status-chip status-chip-blue" style="font-size: 10px; padding: 1px 6px;">${escapeHtml(item.typeCode || 'DINAS')}</span>
                      <span class="status-chip ${vm.unitLabel === 'SMP' ? 'status-chip-blue' : 'status-chip-green'}" style="font-size: 10px; padding: 1px 6px;">${escapeHtml(vm.unitLabel)}</span>
                      ${item.isCombinedMailMerge ? `<span class="status-chip status-chip-purple" style="font-size: 10px; padding: 1px 6px;">Gabungan ${item.mergeCount || item.smartPagesSnapshot?.pages?.length || ''}</span>` : ''}
                    </div>
                  </div>
                </td>
                <td data-label="Nomor &amp; Status Surat">
                  <div class="td-value-stack">
                    <div style="font-family: Consolas, monospace; font-size: 12px; font-weight: 700; color: #0f172a; overflow-wrap: anywhere;">
                      ${escapeHtml(item.nomorSurat)}
                    </div>
                    <div style="display:flex; gap:4px; flex-wrap:wrap; margin-top:5px;">
                      ${vm.statusChipHtml}
                      ${vm.formatChipHtml}
                      ${vm.cloudChipHtml}
                      ${vm.driveChipHtml}
                    </div>
                  </div>
                </td>
                <td data-label="Judul &amp; Keperluan">
                  <div class="td-value-stack">
                    <div style="font-weight: 700; color: #0f172a; line-height: 1.38; overflow-wrap: anywhere;">${escapeHtml(item.title)}</div>
                    ${item.perihal && item.perihal !== item.title ? `<div style="font-size: 11.5px; color: #475569; margin-top: 3px; line-height: 1.4; overflow-wrap: anywhere;">${escapeHtml(item.perihal)}</div>` : ''}
                  </div>
                </td>
                <td data-label="Atas Nama / Pihak">
                  <div class="td-value-stack">
                    <span class="status-chip status-chip-purple" style="font-size: 11.5px; font-weight: 600; white-space: normal; text-align: left; line-height: 1.35;">
                      ${uiIcon('user', 12)}
                      <span>${escapeHtml(item.recipientName || '-')}</span>
                    </span>
                  </div>
                </td>
                <td data-label="Tanggal &amp; Pejabat" style="color: #334155; font-size: 12px;">
                  <div class="td-value-stack">
                    <div style="font-weight: 600;">${escapeHtml(item.tanggalSurat || '-')}</div>
                    ${item.signerName ? `<div style="font-size: 11px; color: #64748b; margin-top: 2px;">${escapeHtml(item.signerName)}</div>` : ''}
                  </div>
                </td>
                <td data-label="Aksi" class="td-actions-cell" style="text-align: right;">
                  <div class="table-action-group">
                    <button type="button" class="btn btn-sm btn-secondary btn-out-view" data-id="${escapeHtml(item.id)}" title="Lihat pratinjau surat (Read-Only)">${uiIcon('eye', 13)}<span>Lihat</span></button>
                    <button type="button" class="btn btn-sm ${vm.isPendingAcc && canApprove ? 'btn-primary acc-glow-btn' : 'btn-secondary'} btn-out-qr" data-id="${escapeHtml(item.id)}" title="Kelola Pengesahan SAH &amp; Barcode QR">${vm.qrBtnLabel}</button>
                    <button type="button" class="btn btn-sm btn-secondary btn-square-sm btn-out-print" data-id="${escapeHtml(item.id)}" title="Cetak (Pilih Barcode QR atau Kosongan TTD Manual)">${uiIcon('printer', 13)}</button>
                    <button type="button" class="btn btn-sm btn-secondary ${item.isCombinedMailMerge ? '' : 'btn-square-sm '}btn-out-pdf" data-id="${escapeHtml(item.id)}" title="${item.isCombinedMailMerge ? 'Unduh Mail Merge ke PDF / ZIP Per Nama' : 'Unduh berkas PDF resmi'}">${uiIcon('filePdf', 13)}${item.isCombinedMailMerge ? '<span>PDF / ZIP</span>' : ''}</button>
                    <button type="button" class="btn btn-sm btn-success btn-square-sm btn-out-download" data-id="${escapeHtml(item.id)}" title="Unduh berkas .docx resmi (Pilih QR atau TTD Manual)">${uiIcon('download', 13)}</button>
                    <button type="button" class="btn btn-sm btn-secondary btn-out-clone" data-id="${escapeHtml(item.id)}" title="Salin isi surat sebagai draf baru di Lembar Kerja (tanpa mengubah arsip ini)">${uiIcon('copy', 13)}<span>Salin</span></button>
                    ${showDeleteActions && canDelete ? `<button type="button" class="btn btn-sm btn-danger btn-out-delete" data-id="${escapeHtml(item.id)}" title="Hapus data Surat Keluar ini">${uiIcon('trash', 13)}<span>Hapus</span></button>` : ''}
                  </div>
                </td>
              </tr>
            `;
            }).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;

  bindOutgoingRowActions(container);
}

export async function ensureOutgoingSnapshotLoaded(rawItem) {
  if (!rawItem) return rawItem;
  let item = { ...rawItem };
  if (item.hasArchivedPdf && !item.archivedPdfBase64) {
    const cachedPdf = await store.getOutgoingPdfCache(item.id);
    if (cachedPdf?.pdfBase64) {
      item.archivedPdfBase64 = cachedPdf.pdfBase64;
      item.archivedPdfFileName = item.archivedPdfFileName || cachedPdf.fileName || '';
      item.archivedPdfPageCount = item.archivedPdfPageCount || cachedPdf.pageCount || 1;
      item.archivedPdfSizeBytes = item.archivedPdfSizeBytes || cachedPdf.sizeBytes || 0;
    }
  }
  const needsSnapFetch = Boolean(item.hasExternalSnapshot && !item.smartPagesSnapshot?.pages?.length);
  const needsPdfFetch = Boolean(item.hasArchivedPdf && !item.archivedPdfBase64);
  if ((needsSnapFetch || needsPdfFetch) && getStoredAuthToken()) {
    const res = await fetchOutgoingDetailCloud(item.id, item.unitId || '');
    if (res.ok && res.item) {
      const { archivedPdfBase64, ...metaItem } = res.item;
      const merged = store.upsertOutgoingLetterFromCloud(metaItem);
      if (archivedPdfBase64) {
        store.saveOutgoingPdfCache(item.id, {
          pdfBase64: archivedPdfBase64,
          fileName: res.item.archivedPdfFileName || '',
          pageCount: res.item.archivedPdfPageCount || 1,
          sizeBytes: res.item.archivedPdfSizeBytes || 0
        });
        return { ...merged, archivedPdfBase64 };
      }
      return merged;
    }
  }
  return item;
}

async function syncPendingOutgoingItemToCloud(item, container) {
  if (!item) return false;
  if (!getStoredAuthToken()) {
    showToast('Masuk akun terlebih dahulu untuk menyinkronkan arsip ke server cloud.', 'warning');
    return false;
  }
  const st = store.getState();
  const targetUnit = item.unitId && (st.authUser?.unitId === 'all' || st.authUser?.role === 'admin' || st.authUser?.unitId === item.unitId)
    ? item.unitId
    : (store.getActiveUnitId?.() || 'smk');
  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
  let batchPayload = null;
  if ((item.verificationStatus === 'sah' || item.isVerifiedSah) && item.verificationId) {
    batchPayload = buildVerificationPayload({
      entry: { ...item, verificationId: item.verificationId, manageToken: item.manageToken, verificationUrl: item.verificationUrl },
      school,
      signerRole: item.signerRole || 'kepala_sekolah'
    });
  }
  const memorySnapshot = item.smartPagesSnapshot || null;
  const res = await recordOutgoingCloud({
    authorizeSah: false,
    signerRole: item.signerRole || 'kepala_sekolah',
    ...(batchPayload ? { verificationPayload: batchPayload } : {}),
    entry: {
      ...item,
      documentSnapshot: item.documentSnapshot || null
    }
  }, targetUnit);

  if (res.ok && res.item) {
    const finalItem = {
      ...res.item,
      ...(res.item.hasExternalSnapshot && !res.item.smartPagesSnapshot?.pages?.length && memorySnapshot
        ? { smartPagesSnapshot: memorySnapshot }
        : {}),
      pendingCloudSync: false,
      cloudSyncError: ''
    };
    store.upsertOutgoingLetterFromCloud(finalItem);
    if (res.syncRev) setLastKnownSyncRev(res.syncRev);
    updateOutgoingListInPlace(container);
    showToast(`✓ Arsip "${item.title}" berhasil disinkronkan ke Server Cloud!`, 'success');
    return true;
  }
  showToast(`Gagal sinkron ke server: ${res.error || 'server tidak merespons'}`, 'error');
  return false;
}

function bindOutgoingEvents(container) {
  const searchInput = container.querySelector('#input-outgoing-search');
  const unitSelect = container.querySelector('#select-outgoing-unit');
  const typeSelect = container.querySelector('#select-outgoing-type');
  const monthSelect = container.querySelector('#select-outgoing-month');
  const yearSelect = container.querySelector('#select-outgoing-year');
  const sortSelect = container.querySelector('#select-outgoing-sort');
  const btnGoCanvas = container.querySelector('#btn-go-canvas-new-out');
  const btnExportCsv = container.querySelector('#btn-out-export-csv');
  const btnPrintRekap = container.querySelector('#btn-out-print-rekap');

  if (searchInput) {
    searchInput.addEventListener('input', () => {
      outgoingSearchQuery = searchInput.value;
      updateOutgoingListInPlace(container);
    });
  }

  if (unitSelect) {
    unitSelect.addEventListener('change', () => {
      outgoingUnitFilter = unitSelect.value;
      updateOutgoingListInPlace(container);
    });
  }

  if (typeSelect) {
    typeSelect.addEventListener('change', () => {
      outgoingTypeFilter = typeSelect.value;
      updateOutgoingListInPlace(container);
    });
  }

  if (monthSelect) {
    monthSelect.addEventListener('change', () => {
      outgoingMonthFilter = monthSelect.value;
      updateOutgoingListInPlace(container);
    });
  }

  if (yearSelect) {
    yearSelect.addEventListener('change', () => {
      outgoingYearFilter = yearSelect.value;
      updateOutgoingListInPlace(container);
    });
  }

  if (btnExportCsv) {
    btnExportCsv.addEventListener('click', () => {
      const filteredItems = getFilteredAndSortedOutgoing();
      if (filteredItems.length === 0) {
        showToast('Tidak ada data Surat Keluar pada filter periode yang dipilih.', 'warning');
        return;
      }
      const periodLabel = formatPeriodLabel(outgoingMonthFilter, outgoingYearFilter);
      const schoolName = store.getSchoolProfile()?.schoolName || 'SMK IT Al-Hawari';
      const csv = exportOutgoingLettersCsv(filteredItems, { schoolName, periodLabel });
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const suffix = `${outgoingYearFilter === 'all' ? 'semua' : outgoingYearFilter}${outgoingMonthFilter !== 'all' ? `-${outgoingMonthFilter}` : ''}`;
      downloadFile(blob, `buku-agenda-surat-keluar-${suffix}.csv`);
      showToast(`✓ Buku Agenda Surat Keluar (${filteredItems.length} baris) berhasil diekspor ke CSV!`, 'success');
    });
  }

  if (btnPrintRekap) {
    btnPrintRekap.addEventListener('click', () => {
      const filteredItems = getFilteredAndSortedOutgoing();
      const periodLabel = formatPeriodLabel(outgoingMonthFilter, outgoingYearFilter);
      const html = buildPrintableAgendaHtml({
        kind: 'outgoing',
        school: store.getSchoolProfile(),
        periodLabel,
        items: filteredItems
      });
      const win = window.open('', '_blank', 'width=1024,height=720');
      if (!win) {
        showToast('Popup diblokir browser — izinkan popup untuk mencetak rekap Buku Agenda.', 'warning');
        return;
      }
      win.document.open();
      win.document.write(html);
      win.document.close();
      setTimeout(() => {
        try { win.focus(); win.print(); } catch {}
      }, 280);
    });
  }

  if (sortSelect) {
    sortSelect.addEventListener('change', () => {
      outgoingSortMode = sortSelect.value;
      updateOutgoingListInPlace(container);
    });
  }

  container.querySelectorAll('[data-out-view]').forEach(btn => {
    btn.addEventListener('click', () => {
      const nextMode = btn.dataset.outView === 'list' ? 'list' : 'card';
      if (nextMode === outgoingViewMode) return;
      outgoingViewMode = persistViewMode(OUTGOING_VIEW_MODE_KEY, nextMode);
      container.querySelectorAll('[data-out-view]').forEach(b => {
        b.classList.toggle('is-active', b.dataset.outView === outgoingViewMode);
      });
      updateOutgoingListInPlace(container);
    });
  });

  if (btnGoCanvas) {
    btnGoCanvas.addEventListener('click', () => {
      const smartTab = document.querySelector('.nav-tab[data-tab="smart-canvas"]');
      if (smartTab) smartTab.click();
    });
  }

  const modal = container.querySelector('#modal-outgoing-preview');
  const btnCloseModal = container.querySelector('#btn-close-out-modal');
  if (btnCloseModal && modal) {
    btnCloseModal.addEventListener('click', () => modal.classList.add('hidden'));
  }

  const delBanner = container.querySelector('#outgoing-delete-mode-banner');
  const btnExitDelMode = container.querySelector('#btn-exit-delete-mode');

  const toggleDeleteMode = (forceState = null) => {
    const st = store.getState();
    if (!canDeleteOutgoingItem(st.authUser, st.authPermissions)) {
      showToast('Mode hapus Surat Keluar hanya diizinkan untuk Administrator atau Kepala Sekolah.', 'warning');
      return;
    }
    showDeleteActions = forceState !== null ? Boolean(forceState) : !showDeleteActions;
    if (delBanner) {
      delBanner.classList.toggle('hidden', !showDeleteActions);
    }
    updateOutgoingListInPlace(container);
    showToast(
      showDeleteActions
        ? 'Mode Hapus Surat Keluar aktif (Alt+D): Tombol Hapus kini tampil di daftar.'
        : 'Mode Hapus disembunyikan kembali.',
      'info'
    );
  };

  if (btnExitDelMode) {
    btnExitDelMode.addEventListener('click', () => toggleDeleteMode(false));
  }

  // Shortcut Keyboard Alt + D untuk memunculkan/menyembunyikan tombol eksekusi Delete
  if (activeAltDHandler) {
    document.removeEventListener('keydown', activeAltDHandler);
  }
  activeAltDHandler = (e) => {
    // Pastikan tab Surat Keluar memang sedang aktif tampil di layar
    if (!document.body.contains(container) || !container.querySelector('#outgoing-list-area')) {
      document.removeEventListener('keydown', activeAltDHandler);
      activeAltDHandler = null;
      showDeleteActions = false;
      return;
    }
    if (document.body?.dataset?.appMode && document.body.dataset.appMode !== 'word') return;
    if (e.altKey && !e.ctrlKey && !e.metaKey && (e.key === 'd' || e.key === 'D' || e.code === 'KeyD')) {
      e.preventDefault();
      toggleDeleteMode();
    }
  };
  document.addEventListener('keydown', activeAltDHandler);
}

function bindOutgoingRowActions(container) {
  const modal = container.querySelector('#modal-outgoing-preview');
  const modalTitle = container.querySelector('#modal-out-title');
  const modalSubtitle = container.querySelector('#modal-out-subtitle');
  const modalBody = container.querySelector('#modal-out-body');
  const btnModalDownload = container.querySelector('#btn-modal-out-download');
  const btnModalPdf = container.querySelector('#btn-modal-out-pdf');
  const btnModalPrint = container.querySelector('#btn-modal-out-print');
  const btnModalClone = container.querySelector('#btn-modal-out-clone');
  const btnModalEditQr = container.querySelector('#btn-modal-out-edit-qr');
  const qrEditToolbar = container.querySelector('#out-qr-edit-toolbar');
  const btnOutQrExpandTtd = container.querySelector('#btn-out-qr-expand-ttd');
  const btnOutQrAuto = container.querySelector('#btn-out-qr-auto');
  const btnOutLayoutAdjust = container.querySelector('#btn-out-layout-adjust');
  const outLayoutBlockBar = container.querySelector('#out-layout-block-bar');
  const outLayoutSelectedLabel = container.querySelector('#out-layout-selected-label');
  const selOutQrSize = container.querySelector('#sel-out-qr-size');
  const selOutQrLayer = container.querySelector('#sel-out-qr-layer');
  const chkOutQrCaption = container.querySelector('#chk-out-qr-caption');
  const btnOutQrCancel = container.querySelector('#btn-out-qr-cancel');
  const btnOutQrSave = container.querySelector('#btn-out-qr-save');

  const qrModal = container.querySelector('#modal-outgoing-qr');
  const btnCloseQrModal = container.querySelector('#btn-close-qr-modal');
  if (btnCloseQrModal && qrModal) {
    btnCloseQrModal.onclick = () => qrModal.classList.add('hidden');
  }
  const verifyPreviewModal = container.querySelector('#modal-outgoing-verify-preview');
  const btnCloseVerifyPreview = container.querySelector('#btn-close-verify-preview');
  if (btnCloseVerifyPreview && verifyPreviewModal) {
    btnCloseVerifyPreview.onclick = () => verifyPreviewModal.classList.add('hidden');
  }

  const delModal = container.querySelector('#modal-confirm-delete-out');
  const delDetailBox = container.querySelector('#del-out-detail-box');
  const btnCloseDelModal = container.querySelector('#btn-close-del-out-modal');
  const btnCancelDel = container.querySelector('#btn-cancel-del-out');
  const btnConfirmDel = container.querySelector('#btn-confirm-del-out');

  const closeDelModal = () => {
    if (delModal) delModal.classList.add('hidden');
  };
  if (btnCloseDelModal) btnCloseDelModal.onclick = closeDelModal;
  if (btnCancelDel) btnCancelDel.onclick = closeDelModal;

  const refreshBulkSelectionUi = () => {
    const bulkBar = container.querySelector('#out-bulk-action-bar');
    const bulkCountEl = container.querySelector('#out-bulk-count-badge');
    const selectAllChk = container.querySelector('#chk-out-select-all');
    const cardSelectAllChk = container.querySelector('#chk-out-card-select-all');
    const rowChks = [...container.querySelectorAll('.chk-out-row')];
    const count = selectedOutgoingIds.size;
    if (bulkBar) bulkBar.classList.toggle('hidden', count === 0);
    if (bulkCountEl) bulkCountEl.textContent = `${count} surat dipilih`;
    const isAllRowChecked = rowChks.length > 0 && rowChks.every(c => c.checked);
    if (selectAllChk && rowChks.length > 0) {
      selectAllChk.checked = isAllRowChecked;
    }
    if (cardSelectAllChk && rowChks.length > 0) {
      cardSelectAllChk.checked = isAllRowChecked;
    }
    rowChks.forEach((chk) => {
      chk.closest('.outgoing-gallery-card')?.classList.toggle('is-selected', chk.checked);
    });
  };

  const handleToggleAllRows = (checked) => {
    container.querySelectorAll('.chk-out-row').forEach((chk) => {
      chk.checked = checked;
      if (checked) selectedOutgoingIds.add(chk.dataset.id);
      else selectedOutgoingIds.delete(chk.dataset.id);
    });
    refreshBulkSelectionUi();
  };

  container.querySelector('#chk-out-select-all')?.addEventListener('change', (e) => {
    handleToggleAllRows(Boolean(e.target.checked));
  });

  const cardSelectAllEl = container.querySelector('#chk-out-card-select-all');
  if (cardSelectAllEl) {
    cardSelectAllEl.onchange = (e) => handleToggleAllRows(Boolean(e.target.checked));
  }

  container.querySelectorAll('.chk-out-row').forEach((chk) => {
    chk.addEventListener('change', () => {
      if (chk.checked) selectedOutgoingIds.add(chk.dataset.id);
      else selectedOutgoingIds.delete(chk.dataset.id);
      refreshBulkSelectionUi();
    });
  });

  const btnBulkClear = container.querySelector('#btn-out-bulk-clear');
  if (btnBulkClear) {
    btnBulkClear.onclick = () => {
      selectedOutgoingIds.clear();
      container.querySelectorAll('.chk-out-row, #chk-out-select-all, #chk-out-card-select-all').forEach(c => { c.checked = false; });
      refreshBulkSelectionUi();
    };
  }

  const btnBulkZipPdf = container.querySelector('#btn-out-bulk-zip-pdf');
  if (btnBulkZipPdf) {
    btnBulkZipPdf.onclick = async () => {
      const ids = [...selectedOutgoingIds];
      if (ids.length === 0) return;
      const itemsToExport = ids
        .map(id => store.getOutgoingLetters().find(x => x.id === id))
        .filter(Boolean);
      if (itemsToExport.length === 0) return;

      const prog = createSahkanProgressController({
        title: 'Unduh ZIP PDF Surat Keluar',
        completeTitle: 'Paket ZIP PDF Siap Diunduh!',
        failTitle: 'Gagal Membuat ZIP PDF',
        subtitle: `Mengemas ${itemsToExport.length} surat terpilih...`,
        steps: [
          'Mengambil snapshot dokumen',
          'Merender PDF Vektor setiap surat',
          'Mengemas semua PDF ke arsip .zip'
        ]
      });

      btnBulkZipPdf.disabled = true;
      try {
        const zipFiles = {};
        let successCount = 0;
        const usedNames = new Set();

        for (let idx = 0; idx < itemsToExport.length; idx++) {
          const item = itemsToExport[idx];
          const pct = Math.round(((idx + 0.5) / itemsToExport.length) * 85);
          prog.update(pct, `Memproses (${idx + 1}/${itemsToExport.length}): ${item.nomorSurat || item.title}...`, 1);
          const outRes = await exportOutgoingItemToPdf(item, { autoDownload: false, silent: true });
          const outBlob = outRes?.blob || outRes?.data;
          if (outBlob && outRes?.pdfName) {
            let entryName = outRes.pdfName;
            let suffix = 2;
            while (usedNames.has(entryName)) {
              entryName = outRes.pdfName.replace(/\.pdf$/i, `_${suffix}.pdf`);
              suffix += 1;
            }
            usedNames.add(entryName);
            zipFiles[entryName] = new Uint8Array(await outBlob.arrayBuffer());
            successCount += 1;
          }
        }

        if (successCount === 0) {
          throw new Error('Tidak ada dokumen valid yang berhasil dirender menjadi PDF.');
        }

        prog.update(92, `Mengompres ${successCount} berkas PDF ke arsip ZIP...`, 2);
        const zipBlob = await createZipPackage(zipFiles, 'blob');
        const dateSlug = new Date().toISOString().slice(0, 10);
        const zipName = `Arsip_PDF_Surat_Keluar_${dateSlug}.zip`;
        downloadFile(zipBlob, zipName, 'application/zip');
        await prog.complete(`✓ ${successCount} berkas PDF dikemas dalam "${zipName}".`);
        showToast(`✓ Berhasil mengunduh ${successCount} PDF dalam satu arsip ZIP.`, 'success');
      } catch (err) {
        await prog.fail(err?.message || 'Gagal menyusun ZIP PDF.');
        showToast(err?.message || 'Gagal menyusun ZIP PDF massal.', 'error');
      } finally {
        btnBulkZipPdf.disabled = false;
      }
    };
  }

  const btnBulkDrive = container.querySelector('#btn-out-bulk-drive');
  if (btnBulkDrive) {
    btnBulkDrive.onclick = async () => {
      const ids = [...selectedOutgoingIds];
      if (ids.length === 0) return;
      if (!getStoredAuthToken()) {
        showToast('Masuk dengan akun sekolah terlebih dahulu untuk arsip Google Drive.', 'warning');
        return;
      }
      const prog = createSahkanProgressController({
        title: 'Arsip Massal ke Google Drive',
        completeTitle: 'Arsip Google Drive Selesai!',
        failTitle: 'Arsip Drive Terganggu',
        subtitle: `Mengarsipkan ${ids.length} surat terpilih ke Drive...`,
        steps: [
          'Menyiapkan koneksi Google Drive',
          'Mengunggah surat ke folder unit',
          'Menyegarkan status arsip'
        ]
      });

      btnBulkDrive.disabled = true;
      let okCount = 0;
      let failCount = 0;
      try {
        for (let idx = 0; idx < ids.length; idx++) {
          const item = store.getOutgoingLetters().find(x => x.id === ids[idx]);
          if (!item) { failCount += 1; continue; }
          prog.update(10 + Math.round(((idx + 0.5) / ids.length) * 80), `Mengarsipkan (${idx + 1}/${ids.length}): ${item.nomorSurat || item.title}...`, 1);
          const unitId = resolveOutgoingUnitId(item);
          const syncRes = await syncDriveCloud({ mode: 'single_outgoing', outgoingId: item.id, unitId });
          if (syncRes?.ok) {
            okCount += 1;
            if (syncRes.item) store.upsertOutgoingLetterFromCloud(syncRes.item);
            else store.upsertOutgoingLetterFromCloud({ ...item, driveSynced: true });
            if (syncRes.syncRev) setLastKnownSyncRev(syncRes.syncRev);
          } else {
            failCount += 1;
          }
        }
        selectedOutgoingIds.clear();
        await prog.complete(`✓ ${okCount} surat terarsip ke Google Drive${failCount > 0 ? ` (${failCount} gagal)` : ''}.`);
        showToast(`Arsip Drive massal selesai: ${okCount} berhasil${failCount > 0 ? `, ${failCount} gagal` : ''}.`, okCount > 0 ? 'success' : 'warning');
        renderOutgoingLettersView(container);
      } catch (err) {
        await prog.fail(err?.message || 'Gagal mengarsipkan ke Google Drive.');
        showToast(err?.message || 'Gagal arsip Drive massal.', 'error');
      } finally {
        btnBulkDrive.disabled = false;
      }
    };
  }

  container.querySelectorAll('.btn-out-delete').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item || !delModal) return;

      if (delDetailBox) {
        delDetailBox.innerHTML = `
          <div><strong>No. Urut:</strong> #${String(item.sequenceNumber || 0).padStart(3, '0')}</div>
          <div><strong>Nomor Surat:</strong> ${escapeHtml(item.nomorSurat)}</div>
          <div><strong>Judul:</strong> ${escapeHtml(item.title)}</div>
          <div><strong>Atas Nama:</strong> ${escapeHtml(item.recipientName)}</div>
        `;
      }
      delModal.classList.remove('hidden');

      if (btnConfirmDel) {
        btnConfirmDel.onclick = async () => {
          btnConfirmDel.disabled = true;
          try {
            if (getStoredAuthToken()) {
              const delRes = await deleteOutgoingCloud(item.id, {
                unitId: resolveOutgoingUnitId(item),
                verificationId: item.verificationId || ''
              });
              if (!delRes.ok) {
                closeDelModal();
                showToast(delRes.error || 'Gagal menghapus surat keluar di server cloud.', 'error');
                return;
              }
            }
            store.removeOutgoingLetter(item.id);
            closeDelModal();
            showToast(`Data Surat Keluar #${String(item.sequenceNumber || 0).padStart(3, '0')} (${item.nomorSurat}) dihapus.`, 'success');
            renderOutgoingLettersView(container);
          } finally {
            btnConfirmDel.disabled = false;
          }
        };
      }
    });
  });

  container.querySelectorAll('.btn-out-sync-server').forEach(btn => {
    btn.addEventListener('click', async () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item) return;
      btn.disabled = true;
      btn.innerHTML = `${uiIcon('loader', 11, 'spin-icon')}<span>Mengunggah...</span>`;
      await syncPendingOutgoingItemToCloud(item, container);
    });
  });

  container.querySelectorAll('.btn-out-view').forEach(btn => {
    const openPreview = async () => {
      let item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item || !modal) return;

      modalTitle.textContent = `${item.title} (#${String(item.sequenceNumber || 0).padStart(3, '0')})`;
      modalSubtitle.textContent = `No: ${item.nomorSurat} • Atas Nama: ${item.recipientName} • Tanggal: ${item.tanggalSurat}`;
      modal.dataset.activeId = item.id;
      modal.classList.remove('hidden');

      const needsCloudDetail = Boolean(
        ((item.hasExternalSnapshot && !item.smartPagesSnapshot?.pages?.length) || (item.hasArchivedPdf && !item.archivedPdfBase64))
      );
      if (needsCloudDetail) {
        modalBody.innerHTML = `<div style="padding:48px 24px;text-align:center;color:#475569;font-size:13.5px;">${uiIcon('loader', 20, 'spin-icon')}<div style="margin-top:10px;font-weight:600;">${item.hasArchivedPdf ? 'Memuat Arsip PDF Vektor 1:1...' : `Memuat seluruh halaman arsip (${item.mergeCount || item.snapshotPageCount || ''} surat) dari Server Cloud...`}</div></div>`;
        item = await ensureOutgoingSnapshotLoaded(item);
        if (modal.dataset.activeId !== item.id || modal.classList.contains('hidden')) return;
      }

      const renderReadonlyPreviewBody = async (targetItem) => {
        qrEditToolbar?.classList.add('hidden');
        const isEditableQr = Boolean(
          (targetItem.verificationStatus === 'sah' || targetItem.isVerifiedSah) &&
          targetItem.verificationStatus !== 'revoked' &&
          targetItem.qrDataUrl &&
          !targetItem.isCombinedMailMerge
        );
        if (btnModalEditQr) {
          btnModalEditQr.classList.toggle('hidden', !isEditableQr);
        }

        if (modalBody._previewResizeObserver) {
          try { modalBody._previewResizeObserver.disconnect(); } catch {}
          modalBody._previewResizeObserver = null;
        }

        if (targetItem.archivedPdfBase64) {
          try {
            await renderPdfBase64ToCanvasGallery(targetItem.archivedPdfBase64, modalBody, {
              pageCountHint: targetItem.archivedPdfPageCount || 1,
              sizeBytes: targetItem.archivedPdfSizeBytes || 0
            });
            return;
          } catch (pdfErr) {
            console.warn('[Outgoing PDF Preview] Fallback ke HTML snapshot:', pdfErr);
          }
        }

        modalBody.innerHTML = renderReadOnlyDocumentHtml(targetItem);
        const runPreviewSync = () => {
          if (!modal || modal.classList.contains('hidden') || modal.dataset.activeId !== targetItem.id) return;
          syncOutgoingPreviewContainer(modalBody, targetItem);
        };
        requestAnimationFrame(() => {
          runPreviewSync();
          requestAnimationFrame(runPreviewSync);
        });
        setTimeout(runPreviewSync, 80);
        if (typeof ResizeObserver !== 'undefined') {
          const ro = new ResizeObserver(() => runPreviewSync());
          ro.observe(modalBody);
          modalBody._previewResizeObserver = ro;
        }
      };

      const enterQrRepositionMode = async () => {
        item = await ensureOutgoingSnapshotLoaded(item);
        if (modal.dataset.activeId !== item.id || modal.classList.contains('hidden')) return;

        if (modalBody._previewResizeObserver) {
          try { modalBody._previewResizeObserver.disconnect(); } catch {}
          modalBody._previewResizeObserver = null;
        }

        btnModalEditQr?.classList.add('hidden');
        qrEditToolbar?.classList.remove('hidden');

        // Render HTML sheet 1:1 tanpa QR statis lalu pasang floating QR interaktif
        modalBody.innerHTML = renderReadOnlyDocumentHtml({ ...item, qrDataUrl: '' }, { signatureMode: 'manual' });
        const syncScaleOnly = () => {
          if (!modal || modal.classList.contains('hidden') || modal.dataset.activeId !== item.id) return;
          syncOutgoingPreviewContainer(modalBody, { ...item, qrDataUrl: '' });
        };
        syncScaleOnly();
        if (typeof ResizeObserver !== 'undefined') {
          const ro = new ResizeObserver(() => syncScaleOnly());
          ro.observe(modalBody);
          modalBody._previewResizeObserver = ro;
        }

        const stages = [...modalBody.querySelectorAll('.floating-qr-stage')];
        const schoolEff = store.getEffectiveSchoolForDocument(item.documentSnapshot || item) || store.getState().schoolProfile || {};
        const rawP = item.qrPlacement || item.documentSnapshot?.qrPlacement || findPreferredSignatureQrPlacement(item.documentSnapshot, stages.length, schoolEff);
        let draftPlacement = normalizeQrPlacement(rawP, stages.length);
        if (!draftPlacement.customPositioned && stages.length > 0) {
          draftPlacement = calibratePlacementFromDom(stages, draftPlacement, draftPlacement.sizePx || 94, {
            docModel: item.documentSnapshot || null,
            school: schoolEff,
            preserveExplicitSize: Boolean(rawP?.sizePx)
          });
        }

        const syncControlsFromDraft = () => {
          if (selOutQrSize) {
            const targetOpt = ['60', '76', '94', '110'].includes(String(draftPlacement.sizePx)) ? String(draftPlacement.sizePx) : '94';
            selOutQrSize.value = targetOpt;
          }
          if (selOutQrLayer) selOutQrLayer.value = draftPlacement.layer === 'behind' ? 'behind' : 'front';
          if (chkOutQrCaption) chkOutQrCaption.checked = draftPlacement.showCaption !== false;
        };
        syncControlsFromDraft();

        // Snapshot HTML asli halaman untuk Reset & menjaga keutuhan teks (hanya tata letak/spasi berubah)
        const originalPageHtmls = [...modalBody.querySelectorAll('.outgoing-readonly-page')].map(el => el.innerHTML);
        let layoutAdjustActive = false;
        let selectedLayoutBlock = null;
        let layoutDirty = false;

        const clearSelectedLayoutHighlight = () => {
          modalBody.querySelectorAll('.is-layout-selected').forEach(el => el.classList.remove('is-layout-selected'));
          selectedLayoutBlock = null;
        };

        const setLayoutAdjustActive = (nextVal) => {
          layoutAdjustActive = Boolean(nextVal);
          btnOutLayoutAdjust?.classList.toggle('btn-primary', layoutAdjustActive);
          btnOutLayoutAdjust?.classList.toggle('btn-secondary', !layoutAdjustActive);
          outLayoutBlockBar?.classList.toggle('hidden', !layoutAdjustActive);
          modalBody.querySelectorAll('.outgoing-readonly-page').forEach(pg => {
            pg.classList.toggle('is-layout-adjust-mode', layoutAdjustActive);
          });
          if (!layoutAdjustActive) {
            clearSelectedLayoutHighlight();
          } else if (outLayoutSelectedLabel) {
            outLayoutSelectedLabel.textContent = 'Klik teks / paragraf / blok TTD di bawah untuk geser atau tambah jarak.';
          }
        };
        setLayoutAdjustActive(false);

        modalBody.onclick = (ev) => {
          if (!layoutAdjustActive) return;
          if (ev.target.closest('.floating-qr-box, .floating-qr-stage')) return;
          const pageEl = ev.target.closest('.outgoing-readonly-page');
          if (!pageEl) return;
          const candidate = ev.target.closest('.outgoing-readonly-page td, .outgoing-readonly-page th, .outgoing-readonly-page p, .outgoing-readonly-page h1, .outgoing-readonly-page h2, .outgoing-readonly-page h3, .outgoing-readonly-page h4, .outgoing-readonly-page ul, .outgoing-readonly-page ol, .outgoing-readonly-page div');
          if (!candidate || candidate === pageEl) return;
          ev.preventDefault();
          ev.stopPropagation();
          clearSelectedLayoutHighlight();
          selectedLayoutBlock = candidate;
          selectedLayoutBlock.classList.add('is-layout-selected');
          if (outLayoutSelectedLabel) {
            const previewTxt = String(selectedLayoutBlock.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 38) || selectedLayoutBlock.tagName;
            outLayoutSelectedLabel.textContent = `Blok terpilih: "${previewTxt}${previewTxt.length >= 38 ? '...' : ''}"`;
          }
        };

        const applyLayoutBlockAction = (act) => {
          if (act === 'reset') {
            clearSelectedLayoutHighlight();
            modalBody.querySelectorAll('.outgoing-readonly-page').forEach((pg, idx) => {
              if (originalPageHtmls[idx] !== undefined) pg.innerHTML = originalPageHtmls[idx];
            });
            layoutDirty = false;
            showToast('Tata letak halaman dikembalikan ke kondisi awal.', 'info');
            return;
          }
          if (!selectedLayoutBlock || !modalBody.contains(selectedLayoutBlock)) {
            showToast('Klik dulu bagian teks atau blok TTD pada surat yang ingin diatur posisinya.', 'info');
            return;
          }
          const cs = window.getComputedStyle(selectedLayoutBlock);
          const curTop = parseFloat(selectedLayoutBlock.style.marginTop || cs.marginTop || '0') || 0;
          const curLeft = parseFloat(selectedLayoutBlock.style.marginLeft || cs.marginLeft || '0') || 0;
          const isTableCell = selectedLayoutBlock.tagName === 'TD' || selectedLayoutBlock.tagName === 'TH';
          if (act === 'up' || act === 'down') {
            const delta = act === 'down' ? 6 : -6;
            if (isTableCell) {
              const curPad = parseFloat(selectedLayoutBlock.style.paddingTop || cs.paddingTop || '0') || 0;
              selectedLayoutBlock.style.paddingTop = `${Math.max(0, Math.round(curPad + delta))}px`;
            } else {
              selectedLayoutBlock.style.marginTop = `${Math.max(-12, Math.round(curTop + delta))}px`;
            }
          } else if (act === 'left' || act === 'right') {
            const delta = act === 'right' ? 12 : -12;
            if (isTableCell) {
              const curPadL = parseFloat(selectedLayoutBlock.style.paddingLeft || cs.paddingLeft || '0') || 0;
              selectedLayoutBlock.style.paddingLeft = `${Math.max(0, Math.round(curPadL + delta))}px`;
            } else {
              selectedLayoutBlock.style.marginLeft = `${Math.max(0, Math.round(curLeft + delta))}px`;
            }
          } else if (act === 'align-left') {
            selectedLayoutBlock.style.textAlign = 'left';
          } else if (act === 'align-center') {
            selectedLayoutBlock.style.textAlign = 'center';
          } else if (act === 'align-right') {
            selectedLayoutBlock.style.textAlign = 'right';
          } else if (act === 'align-justify') {
            selectedLayoutBlock.style.textAlign = 'justify';
          }
          layoutDirty = true;
        };

        container.querySelectorAll('[data-out-layout-act]').forEach(btn => {
          btn.onclick = () => applyLayoutBlockAction(btn.dataset.outLayoutAct);
        });

        const expandTtdSpaceForQr = () => {
          const desiredSize = Number(selOutQrSize?.value || draftPlacement.sizePx || 94) || 94;
          const targetGapPx = Math.max(96, desiredSize + 26);
          const pages = [...modalBody.querySelectorAll('.outgoing-readonly-page')];
          const signerHints = [
            String(schoolEff?.principalName || '').split(',')[0].trim().toLowerCase(),
            String(schoolEff?.tuName || '').split(',')[0].trim().toLowerCase(),
            String(item.signerName || '').split(',')[0].trim().toLowerCase(),
            'dian nurhamdani',
            'yangyang budiman'
          ].filter(s => s.length >= 5);

          let adjusted = false;
          for (let pIdx = pages.length - 1; pIdx >= 0 && !adjusted; pIdx -= 1) {
            const pg = pages[pIdx];
            // 1. Cek tabel TTD (.smart-sig-cell atau td berisi nama penandatangan / Kepala Sekolah)
            const sigCells = [...pg.querySelectorAll('td')].filter(td => {
              const t = String(td.textContent || '').toLowerCase();
              return td.classList.contains('smart-sig-cell')
                || (t.length <= 260 && (signerHints.some(h => t.includes(h)) || /kepala\s+sekolah|tata\s+usaha/i.test(t)));
            });
            if (sigCells.length > 0) {
              const cell = sigCells[sigCells.length - 1];
              const pChildren = [...cell.querySelectorAll('p, div')];
              const nameEl = pChildren.find(el => signerHints.some(h => String(el.textContent || '').toLowerCase().includes(h)) || /\b(?:nip|nuptk)\b/i.test(el.textContent || ''));
              if (nameEl) {
                const curM = parseFloat(nameEl.style.marginTop || '0') || 0;
                nameEl.style.marginTop = `${Math.max(Math.round(targetGapPx * 0.72), curM + 28)}px`;
                adjusted = true;
                break;
              }
              // Tambahkan baris kosong (<br>) di antara Kepala Sekolah dan nama bold/underline di dalam cell
              const brNodes = [...cell.querySelectorAll('br')];
              const boldNameEl = [...cell.querySelectorAll('strong, u, b')].find(el => signerHints.some(h => String(el.textContent || '').toLowerCase().includes(h)));
              if (boldNameEl && brNodes.length > 0) {
                const neededBrs = Math.max(2, Math.ceil(targetGapPx / 20) - 2);
                const parent = boldNameEl.parentNode;
                for (let k = 0; k < neededBrs; k += 1) {
                  const sp = document.createElement('br');
                  sp.setAttribute('data-qr-spacer', '1');
                  parent.insertBefore(sp, boldNameEl);
                }
                adjusted = true;
                break;
              }
            }

            // 2. Cek blok paragraf bebas (<p> / <div>) penandatangan
            const blocks = [...pg.children].filter(el => !el.closest('table'));
            const nameIdx = blocks.findIndex(el => signerHints.some(h => String(el.textContent || '').toLowerCase().includes(h)));
            if (nameIdx > 0) {
              const nameEl = blocks[nameIdx];
              const prevEl = blocks[nameIdx - 1];
              const prevRect = prevEl.getBoundingClientRect();
              const nameRect = nameEl.getBoundingClientRect();
              const zoom = Number(modalBody.querySelector('.outgoing-preview-stack')?.style.getPropertyValue('--prev-scale')) || 1;
              const currentGap = Math.max(0, (nameRect.top - prevRect.bottom) / Math.max(0.2, zoom));
              const addPx = Math.max(24, Math.round(targetGapPx - currentGap));
              const curMt = parseFloat(nameEl.style.marginTop || '0') || 0;
              nameEl.style.marginTop = `${curMt + addPx}px`;
              adjusted = true;
              break;
            }
          }

          if (adjusted) {
            layoutDirty = true;
            const resetBase = { ...draftPlacement, sizePx: desiredSize, customPositioned: false };
            draftPlacement = calibratePlacementFromDom(stages, resetBase, desiredSize, {
              docModel: item.documentSnapshot || null,
              school: schoolEff,
              preserveExplicitSize: true
            });
            draftPlacement.customPositioned = true;
            syncControlsFromDraft();
            remountInteractive();
            showToast('✓ Ruang TTD diperluas & Barcode QR otomatis dipaskan ke tengah celah!', 'success');
          } else {
            showToast('Gunakan tombol "Atur Posisi Teks" untuk memilih baris nama pejabat lalu klik "↓ Turunkan".', 'info');
          }
        };

        if (btnOutLayoutAdjust) {
          btnOutLayoutAdjust.onclick = () => setLayoutAdjustActive(!layoutAdjustActive);
        }
        if (btnOutQrExpandTtd) {
          btnOutQrExpandTtd.onclick = expandTtdSpaceForQr;
        }

        const remountInteractive = () => {
          mountInteractiveFloatingQr({
            stages,
            verification: {
              isVerifiedSah: true,
              verificationStatus: 'sah',
              qrDataUrl: item.qrDataUrl,
              signerRole: item.signerRole || 'kepala_sekolah',
              signerName: item.signerName || ''
            },
            rawPlacement: draftPlacement,
            docModel: item.documentSnapshot || null,
            school: schoolEff,
            getZoomScale: () => Number(modalBody.querySelector('.outgoing-preview-stack')?.style.getPropertyValue('--prev-scale')) || 1,
            onPlacementChange: (nextP) => {
              draftPlacement = { ...nextP };
              syncControlsFromDraft();
            }
          });
        };

        requestAnimationFrame(() => {
          syncScaleOnly();
          remountInteractive();
        });

        if (btnOutQrAuto) {
          btnOutQrAuto.onclick = () => {
            const resetBase = { ...draftPlacement, customPositioned: false };
            draftPlacement = calibratePlacementFromDom(stages, resetBase, draftPlacement.sizePx || 94, {
              docModel: item.documentSnapshot || null,
              school: schoolEff,
              preserveExplicitSize: true
            });
            draftPlacement.customPositioned = true;
            syncControlsFromDraft();
            remountInteractive();
            showToast('Barcode QR dipaskan otomatis ke ruang TTD.', 'info');
          };
        }
        if (selOutQrSize) {
          selOutQrSize.onchange = () => {
            draftPlacement = { ...draftPlacement, sizePx: Number(selOutQrSize.value) || 94, customPositioned: true };
            remountInteractive();
          };
        }
        if (selOutQrLayer) {
          selOutQrLayer.onchange = () => {
            draftPlacement = { ...draftPlacement, layer: selOutQrLayer.value === 'behind' ? 'behind' : 'front', customPositioned: true };
            remountInteractive();
          };
        }
        if (chkOutQrCaption) {
          chkOutQrCaption.onchange = () => {
            draftPlacement = { ...draftPlacement, showCaption: Boolean(chkOutQrCaption.checked), customPositioned: true };
            remountInteractive();
          };
        }
        if (btnOutQrCancel) {
          btnOutQrCancel.onclick = () => {
            modalBody.onclick = null;
            setLayoutAdjustActive(false);
            void renderReadonlyPreviewBody(item);
          };
        }
        if (btnOutQrSave) {
          btnOutQrSave.onclick = async () => {
            btnOutQrSave.disabled = true;
            try {
              setLayoutAdjustActive(false);
              modalBody.onclick = null;
              clearSelectedLayoutHighlight();

              const domAnchor = measureQrDomAnchor(stages, draftPlacement);
              const finalPlacement = normalizeQrPlacement({
                ...draftPlacement,
                customPositioned: true,
                ...(domAnchor ? { domAnchor } : {})
              }, stages.length);
              const nowIso = new Date().toISOString();
              const sheetEls = [...modalBody.querySelectorAll('.smart-paper-sheet')];
              const capturedPages = sheetEls.map((sh, idx) => {
                const pgEl = sh.querySelector('.outgoing-readonly-page');
                const origPage = Array.isArray(item.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages[idx] : null;
                return {
                  ...(origPage || { id: `out-page-${idx + 1}` }),
                  html: pgEl ? pgEl.innerHTML : (origPage?.html || '<p><br></p>')
                };
              });
              const updatedSmartSnap = layoutDirty && capturedPages.length > 0
                ? {
                    ...(item.smartPagesSnapshot || {}),
                    letterOptions: item.smartPagesSnapshot?.letterOptions || store.getLetterOptions(),
                    pages: capturedPages
                  }
                : null;
              const nextDocSnap = item.documentSnapshot && typeof item.documentSnapshot === 'object'
                ? { ...item.documentSnapshot, qrPlacement: finalPlacement }
                : item.documentSnapshot;
              let updatedItem = {
                ...item,
                qrPlacement: finalPlacement,
                qrPlacementUpdatedAt: nowIso,
                ...(updatedSmartSnap ? { smartPagesSnapshot: updatedSmartSnap } : {}),
                ...(nextDocSnap ? { documentSnapshot: nextDocSnap } : {})
              };

              if (getStoredAuthToken()) {
                let cloudQrRes = await updateOutgoingQrPlacementCloud(
                  item.id,
                  finalPlacement,
                  resolveOutgoingUnitId(item),
                  updatedSmartSnap ? { smartPagesSnapshot: updatedSmartSnap } : {}
                );
                if (!cloudQrRes?.ok && cloudQrRes?.status === 404) {
                  let fallbackVerPayload = null;
                  if ((updatedItem.verificationStatus === 'sah' || updatedItem.isVerifiedSah) && updatedItem.verificationId) {
                    fallbackVerPayload = buildVerificationPayload({
                      entry: {
                        ...updatedItem,
                        verificationId: updatedItem.verificationId,
                        manageToken: updatedItem.manageToken,
                        verificationUrl: updatedItem.verificationUrl
                      },
                      school: schoolEff,
                      signerRole: updatedItem.signerRole || 'kepala_sekolah'
                    });
                  }
                  cloudQrRes = await recordOutgoingCloud({
                    authorizeSah: false,
                    signerRole: updatedItem.signerRole || 'kepala_sekolah',
                    ...(fallbackVerPayload ? { verificationPayload: fallbackVerPayload } : {}),
                    entry: {
                      ...updatedItem,
                      documentSnapshot: nextDocSnap || updatedItem.documentSnapshot || null
                    }
                  }, resolveOutgoingUnitId(updatedItem));
                }
                if (!cloudQrRes?.ok) {
                  throw new Error(cloudQrRes?.error || 'Gagal menyimpan tata letak ke server.');
                }
                if (cloudQrRes.item) {
                  updatedItem = store.upsertOutgoingLetterFromCloud({
                    ...updatedItem,
                    ...cloudQrRes.item,
                    qrPlacement: finalPlacement,
                    ...(updatedSmartSnap && !cloudQrRes.item.smartPagesSnapshot ? { smartPagesSnapshot: updatedSmartSnap } : {}),
                    ...(nextDocSnap ? { documentSnapshot: nextDocSnap } : {})
                  });
                  if (cloudQrRes.syncRev) setLastKnownSyncRev(cloudQrRes.syncRev);
                } else {
                  store.upsertOutgoingLetterFromCloud(updatedItem);
                }
              } else {
                store.upsertOutgoingLetterFromCloud(updatedItem);
              }

              if (updatedItem.hasArchivedPdf && updatedItem.documentSnapshot) {
                try {
                  const frozen = await buildFrozenOutgoingVectorPdf({
                    docModel: updatedItem.documentSnapshot,
                    qrDataUrl: updatedItem.qrDataUrl || '',
                    qrPlacement: finalPlacement,
                    pageSheetEls: sheetEls,
                    signerRole: updatedItem.signerRole || 'kepala_sekolah',
                    signerName: updatedItem.signerName || '',
                    school: schoolEff,
                    entryBase: updatedItem
                  });
                  if (frozen?.pdfBase64) {
                    store.saveOutgoingPdfCache(updatedItem.id, { pdfBase64: frozen.pdfBase64, ...frozen.archivedPdfMeta });
                    updatedItem = { ...updatedItem, archivedPdfBase64: frozen.pdfBase64, ...(frozen.archivedPdfMeta || {}) };
                    if (getStoredAuthToken()) {
                      const savePdfRes = await saveOutgoingPdfCloud({
                        outgoingId: updatedItem.id,
                        pdfBase64: frozen.pdfBase64,
                        archivedPdfMeta: frozen.archivedPdfMeta
                      }, resolveOutgoingUnitId(updatedItem));
                      if (savePdfRes?.ok && savePdfRes.item) {
                        updatedItem = store.upsertOutgoingLetterFromCloud({ ...savePdfRes.item, archivedPdfBase64: frozen.pdfBase64 });
                        if (savePdfRes.syncRev) setLastKnownSyncRev(savePdfRes.syncRev);
                      }
                    }
                  }
                } catch (pdfRebuildErr) {
                  console.warn('[Outgoing QR Reposition] Gagal rebuild PDF 1:1:', pdfRebuildErr);
                }
              }

              item = updatedItem;
              await renderReadonlyPreviewBody(item);
              updateOutgoingListInPlace(container);
              showToast('✓ Posisi Barcode QR berhasil dirapikan & disimpan (isi surat tetap terkunci).', 'success');
            } catch (saveErr) {
              console.error('[Outgoing QR Save] Gagal menyimpan tata letak:', saveErr);
              showToast(saveErr?.message || 'Gagal menyimpan posisi QR ke server.', 'error');
            } finally {
              btnOutQrSave.disabled = false;
            }
          };
        }
      };

      if (btnModalEditQr) {
        btnModalEditQr.onclick = () => void enterQrRepositionMode();
      }

      await renderReadonlyPreviewBody(item);

      if (btnModalPrint) {
        btnModalPrint.onclick = () => promptOutgoingActionWithChoice(item, 'print', container);
      }
      if (btnModalPdf) {
        btnModalPdf.onclick = () => item.isCombinedMailMerge
          ? openMailMergeOutgoingExportModal(item)
          : exportOutgoingItemToPdf(item);
      }
      if (btnModalDownload) {
        btnModalDownload.onclick = () => item.isCombinedMailMerge
          ? openMailMergeOutgoingExportModal(item)
          : promptOutgoingActionWithChoice(item, 'docx', container);
      }
      if (btnModalClone) {
        btnModalClone.onclick = () => {
          modal.classList.add('hidden');
          cloneOutgoingItem(item, 'smart');
        };
      }
    };
    btn.addEventListener('click', openPreview);
    if (btn.classList.contains('doc-card-thumb-trigger')) {
      btn.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault();
          openPreview();
        }
      });
    }
  });

  container.querySelectorAll('.btn-out-qr').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) openOutgoingQrModal(item, container);
    });
  });

  container.querySelectorAll('.btn-out-print').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) promptOutgoingActionWithChoice(item, 'print', container);
    });
  });

  container.querySelectorAll('.btn-out-pdf').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item) return;
      if (item.isCombinedMailMerge) {
        openMailMergeOutgoingExportModal(item);
      } else {
        exportOutgoingItemToPdf(item);
      }
    });
  });

  container.querySelectorAll('.btn-out-download').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item) return;
      if (item.isCombinedMailMerge) {
        openMailMergeOutgoingExportModal(item);
      } else {
        promptOutgoingActionWithChoice(item, 'docx', container);
      }
    });
  });

  container.querySelectorAll('.btn-out-clone').forEach(btn => {
    btn.addEventListener('click', async () => {
      let item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) {
        item = await ensureOutgoingSnapshotLoaded(item);
        cloneOutgoingItem(item, 'smart');
      }
    });
  });
}

async function authorizeExistingOutgoingItem(item, signerRole = 'kepala_sekolah') {
  const st = store.getState();
  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
  const roleCheck = canSignWithRole(st.authUser, st.authPermissions, signerRole);
  if (!roleCheck.allowed) {
    showToast(roleCheck.reason || 'Anda tidak memiliki izin pengesahan atas nama pejabat tersebut.', 'error');
    return item;
  }

  const progress = createSahkanProgressController({
    title: 'Memproses Pengesahan Surat Keluar',
    subtitle: `Surat #${String(item.sequenceNumber || '').padStart(3, '0')} (${item.nomorSurat || '-'})`,
    steps: [
      'Validasi data surat & otorisasi',
      'Membangun Barcode QR unik',
      'Mendaftarkan status SAH ke server cloud',
      'Memperbarui arsip Surat Keluar'
    ]
  });

  progress.update(18, 'Menyiapkan payload pengesahan resmi...', 0);
  const payload = buildVerificationPayload({
    entry: {
      ...item,
      documentSnapshot: item.documentSnapshot,
      verificationId: item.verificationId || undefined,
      manageToken: item.manageToken || undefined
    },
    school,
    signerRole
  });
  progress.update(45, 'Menerbitkan Barcode QR verifikasi...', 1);
  const qrDataUrl = item.qrDataUrl && item.verificationId === payload.verificationId
    ? item.qrDataUrl
    : generateQrPngDataUrl(payload.verificationUrl);

  progress.update(72, 'Mendaftarkan pengesahan ke server cloud...', 2);
  if (getStoredAuthToken()) {
    const res = await authorizeOutgoingCloud({
      outgoingId: item.id,
      signerRole,
      verificationPayload: payload,
      qrDataUrl
    });
    if (res.forbidden) {
      await progress.fail(res.error || 'Pengesahan ditolak oleh server.', 2);
      showToast(res.error || 'Pengesahan ditolak oleh server.', 'error');
      return item;
    }
    if (res.ok && res.item) {
      const updatedCloud = store.upsertOutgoingLetterFromCloud(res.item);
      await progress.complete(`Surat #${String(item.sequenceNumber).padStart(3, '0')} resmi SAH & tersinkron!`);
      showToast(`✓ Surat #${String(item.sequenceNumber).padStart(3, '0')} disahkan & tersinkron ke cloud!`, 'success');
      return updatedCloud;
    }
  }

  const cloudResult = item.cloudSynced && item.verificationStatus === 'revoked'
    ? await updateCloudVerificationStatus({
        verificationId: payload.verificationId,
        manageToken: item.manageToken || payload.manageToken,
        status: 'sah'
      })
    : await registerVerificationInCloud(payload);

  const updated = store.updateOutgoingLetterVerification(item.id, {
    verificationStatus: 'sah',
    isVerifiedSah: true,
    verificationId: payload.verificationId,
    verificationUrl: payload.verificationUrl,
    qrDataUrl,
    manageToken: payload.manageToken,
    signerRole: payload.signerRole,
    signerTitle: payload.signerTitle,
    signerName: payload.signerName,
    signerNip: payload.signerNip,
    signerRank: payload.signerRank,
    verificationStatement: payload.verificationStatement,
    verificationDetails: payload.details,
    cloudSynced: Boolean(cloudResult.ok),
    authorizedAt: new Date().toISOString(),
    revokedAt: null,
    revokedReason: ''
  });

  if (cloudResult.ok) {
    await progress.complete(`Surat #${String(item.sequenceNumber).padStart(3, '0')} resmi SAH & siap dicetak dengan QR!`);
    showToast(`✓ Surat #${String(item.sequenceNumber).padStart(3, '0')} disahkan & tersinkron ke cloud!`, 'success');
  } else {
    await progress.fail(`Gagal menyinkronkan ke cloud (${cloudResult.error || 'offline'}). Disimpan lokal.`, 2);
    showToast(`Surat #${String(item.sequenceNumber).padStart(3, '0')} disahkan secara lokal (${cloudResult.error || 'offline'}). Klik Sinkron Cloud nanti.`, 'warning');
  }
  return updated || item;
}

export function printOutgoingItem(item, { mode = 'manual' } = {}) {
  if (item?.archivedPdfBase64 && (mode === 'qr' || (!item.isVerifiedSah && item.verificationStatus !== 'sah'))) {
    void printPdfBase64Direct(item.archivedPdfBase64);
    return;
  }
  document.getElementById('outgoing-print-sandbox')?.remove();
  const sandbox = document.createElement('div');
  sandbox.id = 'outgoing-print-sandbox';
  sandbox.className = 'print-only-sheet';
  sandbox.innerHTML = renderReadOnlyDocumentHtml(item, { signatureMode: mode, isForPrint: true });
  document.body.appendChild(sandbox);
  document.body.classList.add('printing-outgoing-item');

  if (mode === 'qr') {
    calibrateOutgoingQrStages(sandbox, item);
  }

  const snapOpts = item.smartPagesSnapshot?.letterOptions || {};
  const doc = item.documentSnapshot || {};
  const rawPrintMargins = doc?.pageSetup?.margins || doc?.letterData?.options?.margins || snapOpts.margins || doc?.customMargins || {};
  const normalizedPrintMargins = {
    top: normalizeMarginToCm(rawPrintMargins.top, 2.0),
    bottom: normalizeMarginToCm(rawPrintMargins.bottom, 2.0),
    left: normalizeMarginToCm(rawPrintMargins.left, 2.5),
    right: normalizeMarginToCm(rawPrintMargins.right, 2.0)
  };
  const cleanup = () => {
    document.body.classList.remove('printing-outgoing-item');
    sandbox.remove();
  };

  runSafeWindowPrint({
    paperSize: doc.paperSize || doc?.pageSetup?.paperSize || snapOpts.paperSize,
    orientation: doc.orientation || doc?.pageSetup?.orientation || snapOpts.orientation,
    margins: normalizedPrintMargins,
    onAfterPrint: cleanup
  });
}

export async function promptOutgoingActionWithChoice(rawItem, actionType, container) {
  const item = await ensureOutgoingSnapshotLoaded(rawItem);
  if (!item) return;
  const isRevoked = item.verificationStatus === 'revoked';
  const isPendingAcc = item.verificationStatus === 'pending_acc' || item.accStatus === 'pending';
  const isRejectedAcc = item.verificationStatus === 'rejected';
  const isVerifiedSah = Boolean((item.verificationStatus === 'sah' || item.isVerifiedSah) && !isRevoked && item.qrDataUrl);

  // Tombol Cetak tidak boleh memicu/menampilkan pengesahan:
  // langsung tampilkan pratinjau cetak (tanpa barcode bila belum SAH; pakai QR bila sudah SAH).
  if (actionType === 'print') {
    printOutgoingItem(item, { mode: (isVerifiedSah && !item.isCombinedMailMerge) ? 'qr' : 'manual' });
    return;
  }
  if (item.isCombinedMailMerge) {
    await openMailMergeOutgoingExportModal(item);
    return;
  }
  const itemSchool = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
  const signerInfo = buildSignerSelectionInfo(itemSchool, item.signerRole || 'kepala_sekolah');

  openPrintSignatureChoiceModal({
    actionType,
    isVerifiedSah,
    isRevoked,
    isPendingAcc,
    isRejectedAcc,
    rejectedReason: item.rejectedReason || '',
    nomorSurat: item.nomorSurat,
    title: item.title,
    qrDataUrl: item.qrDataUrl || '',
    defaultSignerRole: item.signerRole || 'kepala_sekolah',
    signerLabel: signerInfo.roleLabel,
    signerName: item.signerName || signerInfo.signerName,
    school: itemSchool,
    onChooseQr: async () => {
      if (actionType === 'print') {
        printOutgoingItem(item, { mode: 'qr' });
      } else {
        await downloadOutgoingItem(item, { mode: 'qr' });
      }
    },
    onChooseManual: async () => {
      if (actionType === 'print') {
        printOutgoingItem(item, { mode: 'manual' });
      } else {
        await downloadOutgoingItem(item, { mode: 'manual' });
      }
    },
    onAuthorizeAndQr: async (selectedRole) => {
      const updatedItem = await authorizeExistingOutgoingItem(item, selectedRole);
      updateOutgoingListInPlace(container);
      if (actionType === 'print') {
        printOutgoingItem(updatedItem, { mode: 'qr' });
      } else {
        await downloadOutgoingItem(updatedItem, { mode: 'qr' });
      }
    },
    onRequestAcc: getStoredAuthToken()
      ? async (selectedRole) => {
          const res = await requestAccCloud({
            outgoingId: item.id,
            signerRole: selectedRole || 'kepala_sekolah'
          });
          if (!res.ok || !res.item) {
            showToast(res.error || 'Gagal mengirim permintaan ACC ke Kepala Sekolah.', 'error');
            return;
          }
          store.upsertOutgoingLetterFromCloud(res.item);
          if (res.syncRev) setLastKnownSyncRev(res.syncRev);
          updateOutgoingListInPlace(container);
          showToast('Permintaan ACC dikirim ke Kepala Sekolah. Antrean otomatis sinkron tanpa refresh!', 'success');
        }
      : null
  });
}

function openOutgoingQrModal(initialItem, container) {
  const modal = container.querySelector('#modal-outgoing-qr');
  const subtitle = container.querySelector('#qr-modal-subtitle');
  const body = container.querySelector('#qr-modal-body');
  if (!modal || !body) return;

  const renderModalContent = () => {
    const st = store.getState();
    const item = store.getOutgoingLetters().find(x => x.id === initialItem.id) || initialItem;
    const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
    const isSah = (item.verificationStatus === 'sah' || item.isVerifiedSah) && item.verificationStatus !== 'revoked';
    const isRevoked = item.verificationStatus === 'revoked';
    const isPendingAcc = item.verificationStatus === 'pending_acc' || item.accStatus === 'pending';
    const canApprove = canApproveOrRejectAcc(st.authUser);
    const activeRole = resolveDefaultAllowedSignerRole(st.authUser, st.authPermissions, item.signerRole || 'kepala_sekolah');
    const roleInfo = buildSignerSelectionInfo(school, item.signerRole || activeRole);
    const selectableRoles = getSelectableSignerRoles(st.authUser, st.authPermissions, SIGNER_ROLE_OPTIONS);
    const canRevoke = canRevokeOutgoingItem(st.authUser, st.authPermissions, item);
    const canRequestAnyRole = st.authUser?.role === 'tu' && Boolean(getStoredAuthToken());

    if (subtitle) {
      subtitle.textContent = `#${String(item.sequenceNumber || 0).padStart(3, '0')} • ${item.nomorSurat} • ${item.title}`;
    }

    const roleSelectHtml = `
      <div style="margin-top: 10px;">
        <label style="display:block;font-size:11.5px;font-weight:700;color:#334155;margin-bottom:6px;">Pilih Pejabat Pengesahan:</label>
        <div class="signer-role-grid">
          ${selectableRoles.map(opt => {
            const info = buildSignerSelectionInfo(school, opt.id);
            const allowClick = opt.allowed || canRequestAnyRole;
            const roleStatusBadge = !opt.allowed
              ? (canRequestAnyRole
                  ? `<div style="font-size:10px;color:#b45309;font-weight:700;margin-top:3px;display:inline-flex;align-items:center;gap:4px;">${uiIcon('sendOut', 10)}<span>Minta ACC Kepala Sekolah</span></div>`
                  : `<div style="font-size:10px;color:#b45309;font-weight:700;margin-top:3px;display:inline-flex;align-items:center;gap:4px;">${uiIcon('lock', 10)}<span>Perlu Izin Kepsek/Admin</span></div>`)
              : (opt.delegated ? `<div style="font-size:10px;color:#15803d;font-weight:700;margin-top:3px;display:inline-flex;align-items:center;gap:4px;">${uiIcon('check', 10)}<span>Izin Delegasi Aktif</span></div>` : '');
            return `
              <label class="signer-role-option ${opt.allowed ? '' : 'is-request-acc'}" title="${escapeHtml(opt.lockReason || opt.description)}">
                <input type="radio" name="modal-out-signer-role" value="${escapeHtml(opt.id)}" ${opt.id === activeRole ? 'checked' : ''} ${allowClick ? '' : 'disabled'} data-allowed="${opt.allowed ? '1' : '0'}" />
                <div class="signer-role-card">
                  <div class="signer-role-title">${escapeHtml(opt.label)}</div>
                  <div class="signer-role-name">${escapeHtml(info.signerName)}</div>
                  ${roleStatusBadge}
                </div>
              </label>
            `;
          }).join('')}
        </div>
      </div>
    `;

    const wireOutgoingQrRevokeButton = (btnRevokeEl) => {
      if (!btnRevokeEl) return;
      btnRevokeEl.onclick = async () => {
        const reason = prompt('Masukkan alasan pencabutan pengesahan surat ini (opsional):', 'Revisi / Pembatalan surat resmi');
        if (reason === null) return;
        btnRevokeEl.disabled = true;
        btnRevokeEl.textContent = 'Mencabut...';

        let cloudOk = false;
        if (getStoredAuthToken()) {
          const res = await revokeOutgoingCloud({
            outgoingId: item.id,
            status: 'revoked',
            reason
          });
          if (res.forbidden) {
            showToast(res.error || 'Tidak memiliki izin mencabut pengesahan ini.', 'error');
            btnRevokeEl.disabled = false;
            btnRevokeEl.innerHTML = `${uiIcon('ban', 13)}<span>Cabut Pengesahan</span>`;
            return;
          }
          cloudOk = res.ok;
        } else if (item.cloudSynced && item.manageToken && item.verificationId) {
          const res = await updateCloudVerificationStatus({
            verificationId: item.verificationId,
            manageToken: item.manageToken,
            status: 'revoked',
            reason
          });
          cloudOk = res.ok;
          if (!res.ok) {
            showToast(`Status dicabut di arsip lokal (${res.error}).`, 'warning');
          }
        }
        store.updateOutgoingLetterVerification(item.id, {
          verificationStatus: 'revoked',
          isVerifiedSah: false,
          revokedAt: new Date().toISOString(),
          revokedReason: reason || 'Pengesahan dibatalkan oleh admin'
        });
        updateOutgoingListInPlace(container);
        renderModalContent();
        showToast(cloudOk ? 'Pengesahan surat dicabut di arsip & cloud.' : 'Pengesahan surat dicabut di arsip lokal.', 'info');
      };
    };

    if (item.isCombinedMailMerge && isSah) {
      const verList = Array.isArray(item.mailMergeVerifications) ? item.mailMergeVerifications : [];
      const totalMerge = Number(item.mergeCount) || verList.length || (Array.isArray(item.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages.length : 1);
      const isDigitalMode = verList.length === 0 && item.verificationMode === 'digital';
      const batchUrl = item.verificationUrl || '';

      body.innerHTML = `
        <div class="choice-status-banner choice-banner-sah" style="margin-bottom:12px;">
          <strong style="display:inline-flex;align-items:center;gap:6px;">${uiIcon('checkCircle', 14)}<span>Sudah Disahkan per Halaman di Mail Merge — Tidak Perlu Pengesahan Ulang</span></strong>
          <span>${escapeHtml(item.verificationStatement || `Arsip Mail Merge (${totalMerge} surat) ini sudah membawa pengesahan SAH langsung pada setiap halamannya.`)}</span>
        </div>

        <div style="display:grid; gap:10px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:14px;">
          <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap:10px;">
            <div>
              <div style="font-size:11px;color:#64748b;font-weight:700;">Atas Nama Pengesahan</div>
              <div style="font-size:13px;font-weight:700;color:#0f172a;">${escapeHtml(roleInfo.roleLabel)} — ${escapeHtml(item.signerName || roleInfo.signerName)}</div>
            </div>
            <div>
              <div style="font-size:11px;color:#64748b;font-weight:700;">Metode &amp; Cakupan Halaman</div>
              <div style="font-size:13px;font-weight:700;color:#15803d;">${verList.length > 0 ? `${verList.length} Barcode QR Unik / Halaman` : (isDigitalMode ? 'TTD Digital Resmi / Halaman' : `Mail Merge SAH (${totalMerge} Surat)`)}</div>
            </div>
          </div>

          <div>
            <div style="font-size:11px;color:#64748b;font-weight:700;">Status Sinkronisasi Server Publik</div>
            <div style="font-size:12.5px;font-weight:600;display:inline-flex;align-items:center;gap:5px;color:${item.cloudSynced ? '#15803d' : '#b45309'};">
              ${item.cloudSynced
                ? `${uiIcon('cloudCheck', 14)}<span>Tersinkron di Netlify Cloud (${verList.length > 0 ? `${verList.length} QR siswa siap dipindai publik` : 'Kartu verifikasi publik aktif'})</span>`
                : `${uiIcon('alertTriangle', 14)}<span>Belum tersinkron penuh ke server publik (klik Sinkron Publik agar kartu verifikasi aktif)</span>`}
            </div>
          </div>

          ${batchUrl ? `
          <div>
            <div style="font-size:11px;color:#64748b;font-weight:700;">Tautan Verifikasi Arsip Gabungan</div>
            <div style="display:flex;gap:6px;margin-top:3px;">
              <input type="text" readonly value="${escapeHtml(batchUrl)}" class="form-control" style="font-family:monospace;font-size:11px;height:30px;padding:4px 8px;" />
              <button type="button" id="btn-mm-copy-url" class="btn btn-sm btn-secondary">Salin</button>
              <button type="button" id="btn-mm-preview-batch" class="btn btn-sm btn-primary">${uiIcon('search', 13)}<span>Pratinjau Scan</span></button>
            </div>
          </div>` : ''}

          <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:2px;">
            ${!item.cloudSynced || !item.verificationId ? `<button type="button" id="btn-mm-sync-public" class="btn btn-sm btn-primary">${uiIcon('cloud', 13)}<span>Sinkron ke Server Publik</span></button>` : ''}
            ${canRevoke ? `<button type="button" id="btn-qr-revoke" class="btn btn-sm btn-danger">${uiIcon('ban', 13)}<span>Cabut Pengesahan</span></button>` : `<span style="font-size:11px;color:#64748b;display:inline-flex;align-items:center;gap:4px;">${uiIcon('lock', 12)}<span>Pencabutan khusus Kepsek/Admin</span></span>`}
          </div>
        </div>

        ${verList.length > 0 ? `
        <div style="margin-top:12px;">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:6px;flex-wrap:wrap;">
            <strong style="font-size:12px;color:#0f172a;">Daftar QR Verifikasi Publik per Penerima (${verList.length})</strong>
            <input type="text" id="mm-qr-filter-input" class="form-control" placeholder="Cari nama atau nomor surat..." style="max-width:220px;height:28px;font-size:11.5px;padding:3px 8px;" />
          </div>
          <div id="mm-qr-list-body" style="max-height:220px;overflow-y:auto;border:1px solid #e2e8f0;border-radius:8px;background:#fff;">
            ${verList.map((v, idx) => {
              const vId = escapeHtml(v.verificationId || '');
              const vName = escapeHtml(v.recipientName || `Penerima ${idx + 1}`);
              const vNomor = escapeHtml(v.nomorSurat || '-');
              const vUrl = escapeHtml(v.verificationUrl || '');
              const searchKey = escapeHtml(`${v.recipientName || ''} ${v.nomorSurat || ''} ${v.verificationId || ''}`.toLowerCase());
              return `
              <div class="mm-ver-row-item" data-search="${searchKey}" style="display:flex;align-items:center;justify-content:space-between;gap:8px;padding:7px 10px;border-bottom:1px solid #f1f5f9;font-size:11.5px;">
                <div style="min-width:0;flex:1;">
                  <div style="font-weight:700;color:#0f172a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${idx + 1}. ${vName}</div>
                  <div style="font-size:10.5px;color:#64748b;font-family:monospace;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${vNomor} • ${vId}</div>
                </div>
                <div style="display:flex;gap:4px;flex-shrink:0;">
                  <button type="button" class="btn btn-sm btn-secondary btn-mm-copy-student-url" data-url="${vUrl}" data-vid="${vId}" style="padding:2px 7px;font-size:10.5px;">Salin</button>
                  <button type="button" class="btn btn-sm btn-primary btn-mm-open-student-ver" data-vid="${vId}" style="padding:2px 8px;font-size:10.5px;">Cek Scan</button>
                </div>
              </div>`;
            }).join('')}
          </div>
        </div>` : ''}
      `;

      body.querySelector('#btn-mm-copy-url')?.addEventListener('click', async () => {
        try {
          await navigator.clipboard.writeText(batchUrl);
          showToast('Tautan verifikasi arsip gabungan disalin.', 'success');
        } catch {
          showToast('Salin tautan langsung dari kotak teks URL.', 'info');
        }
      });

      body.querySelector('#btn-mm-preview-batch')?.addEventListener('click', () => {
        const previewModal = container.querySelector('#modal-outgoing-verify-preview');
        const mount = container.querySelector('#verify-preview-mount');
        if (!previewModal || !mount || !item.verificationId) return;
        previewModal.classList.remove('hidden');
        renderQrVerificationView(mount, item.verificationId, {
          localFallbackOnly: !item.cloudSynced,
          isInlinePreview: true
        });
      });

      const btnMmSync = body.querySelector('#btn-mm-sync-public');
      if (btnMmSync) {
        btnMmSync.onclick = async () => {
          btnMmSync.disabled = true;
          btnMmSync.innerHTML = `${uiIcon('loader', 13, 'spin-icon')}<span>Menyinkronkan...</span>`;
          if (item.pendingCloudSync && getStoredAuthToken()) {
            const uploadedOk = await syncPendingOutgoingItemToCloud(item, container);
            if (uploadedOk) {
              renderModalContent();
              return;
            }
            btnMmSync.disabled = false;
            btnMmSync.innerHTML = `${uiIcon('cloud', 13)}<span>Sinkron ke Server Publik</span>`;
            return;
          }
          const payload = buildVerificationPayload({
            entry: {
              ...item,
              verificationId: item.verificationId || undefined,
              manageToken: item.manageToken || undefined,
              verificationUrl: item.verificationUrl || undefined
            },
            school,
            signerRole: activeRole
          });
          const res = await registerVerificationInCloud(payload);
          if (res.ok) {
            store.updateOutgoingLetterVerification(item.id, {
              verificationId: payload.verificationId,
              verificationUrl: payload.verificationUrl,
              manageToken: payload.manageToken,
              verificationStatement: payload.verificationStatement,
              verificationDetails: payload.details,
              cloudSynced: true
            });
            updateOutgoingListInPlace(container);
            renderModalContent();
            showToast('Kartu verifikasi arsip Mail Merge berhasil disinkronkan ke server publik!', 'success');
          } else {
            btnMmSync.disabled = false;
            btnMmSync.innerHTML = `${uiIcon('cloud', 13)}<span>Sinkron ke Server Publik</span>`;
            showToast(res.error || 'Gagal menyinkronkan ke server publik.', 'error');
          }
        };
      }

      body.querySelector('#mm-qr-filter-input')?.addEventListener('input', (ev) => {
        const q = String(ev.target.value || '').trim();
        body.querySelectorAll('.mm-ver-row-item').forEach((rowEl) => {
          const hay = rowEl.dataset.search || '';
          rowEl.style.display = (!q || matchesSmartQuery(hay, q) > 0) ? 'flex' : 'none';
        });
      });

      body.querySelector('#mm-qr-list-body')?.addEventListener('click', async (ev) => {
        const btnOpen = ev.target.closest('.btn-mm-open-student-ver');
        if (btnOpen) {
          const vId = btnOpen.dataset.vid || '';
          const previewModal = container.querySelector('#modal-outgoing-verify-preview');
          const mount = container.querySelector('#verify-preview-mount');
          if (!previewModal || !mount || !vId) return;
          previewModal.classList.remove('hidden');
          renderQrVerificationView(mount, vId, {
            localFallbackOnly: false,
            isInlinePreview: true
          });
          return;
        }
        const btnCopy = ev.target.closest('.btn-mm-copy-student-url');
        if (btnCopy) {
          const urlToCopy = btnCopy.dataset.url || `${window.location.origin}/?v=${encodeURIComponent(btnCopy.dataset.vid || '')}`;
          try {
            await navigator.clipboard.writeText(urlToCopy);
            showToast('Tautan QR siswa disalin.', 'success');
          } catch {
            showToast(urlToCopy, 'info');
          }
        }
      });

      wireOutgoingQrRevokeButton(body.querySelector('#btn-qr-revoke'));
      return;
    }

    if (isSah && item.qrDataUrl) {
      body.innerHTML = `
        <div class="choice-status-banner choice-banner-sah" style="margin-bottom:12px;">
          <strong style="display:inline-flex;align-items:center;gap:6px;">${uiIcon('checkCircle', 14)}<span>Surat Dinyatakan SAH — Barcode QR Aktif</span></strong>
          <span>${escapeHtml(item.verificationStatement || roleInfo.verificationStatement)}</span>
        </div>

        <div style="display:grid; grid-template-columns: 165px 1fr; gap: 16px; align-items: start; background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:14px;">
          <div style="text-align:center; background:#fff; border:1px solid #cbd5e1; border-radius:8px; padding:10px;">
            <img src="${escapeHtml(item.qrDataUrl)}" alt="QR Pengesahan" style="width:136px;height:136px;display:block;margin:0 auto;" />
            <div style="font-size:10px;color:#15803d;font-weight:700;margin-top:6px;">${escapeHtml(item.verificationId)}</div>
          </div>
          <div style="display:grid; gap:8px;">
            <div>
              <div style="font-size:11px;color:#64748b;font-weight:700;">Atas Nama Pengesahan</div>
              <div style="font-size:13px;font-weight:700;color:#0f172a;">${escapeHtml(roleInfo.roleLabel)} — ${escapeHtml(item.signerName || roleInfo.signerName)}</div>
            </div>
            <div>
              <div style="font-size:11px;color:#64748b;font-weight:700;">Status Sinkronisasi Server Publik</div>
              <div style="font-size:12.5px;font-weight:600;display:inline-flex;align-items:center;gap:5px;color:${item.cloudSynced ? '#15803d' : '#b45309'};">
                ${item.cloudSynced ? `${uiIcon('cloudCheck', 14)}<span>Tersinkron di Netlify Cloud (Siap dipindai dari HP mana pun)</span>` : `${uiIcon('alertTriangle', 14)}<span>Baru Tersimpan Lokal (Klik Sinkron Cloud agar bisa dipindai HP)</span>`}
              </div>
            </div>
            <div>
              <div style="font-size:11px;color:#64748b;font-weight:700;">Tautan Verifikasi QR</div>
              <div style="display:flex;gap:6px;margin-top:3px;">
                <input type="text" readonly value="${escapeHtml(item.verificationUrl)}" class="form-control" style="font-family:monospace;font-size:11px;height:30px;padding:4px 8px;" />
                <button type="button" id="btn-qr-copy-url" class="btn btn-sm btn-secondary">Salin</button>
              </div>
            </div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:4px;">
              <button type="button" id="btn-qr-preview-page" class="btn btn-sm btn-primary">${uiIcon('search', 13)}<span>Pratinjau Halaman Scan</span></button>
              ${!item.cloudSynced ? `<button type="button" id="btn-qr-sync-cloud" class="btn btn-sm btn-secondary" style="border-color:#0284c7;color:#0369a1;">${uiIcon('cloud', 13)}<span>Sinkron Cloud</span></button>` : ''}
              ${(item.drivePdfUrl || item.driveDocxUrl) ? `<a href="${escapeHtml(item.drivePdfUrl || item.driveDocxUrl)}" target="_blank" rel="noopener" class="btn btn-sm btn-secondary" style="text-decoration:none;border-color:#15803d;color:#15803d;">${uiIcon('folder', 13)}<span>${item.drivePdfUrl ? 'Buka PDF di Drive' : 'Buka .docx di Drive'}</span>${uiIcon('externalLink', 11)}</a>` : (getStoredAuthToken() ? `<button type="button" id="btn-qr-push-drive" class="btn btn-sm btn-secondary" style="border-color:#15803d;color:#15803d;">${uiIcon('upload', 13)}<span>Upload .docx ke Drive</span></button>` : '')}
              ${canRevoke ? `<button type="button" id="btn-qr-revoke" class="btn btn-sm btn-danger">${uiIcon('ban', 13)}<span>Cabut Pengesahan</span></button>` : `<span style="font-size:11px;color:#64748b;display:inline-flex;align-items:center;gap:4px;">${uiIcon('lock', 12)}<span>Pencabutan khusus Kepsek/Admin</span></span>`}
            </div>
          </div>
        </div>
      `;

      body.querySelector('#btn-qr-copy-url').onclick = async () => {
        try {
          await navigator.clipboard.writeText(item.verificationUrl || '');
          showToast('Tautan verifikasi disalin ke clipboard.', 'success');
        } catch {
          showToast('Salin tautan langsung dari kotak teks URL.', 'info');
        }
      };

      body.querySelector('#btn-qr-preview-page').onclick = () => {
        const previewModal = container.querySelector('#modal-outgoing-verify-preview');
        const mount = container.querySelector('#verify-preview-mount');
        if (!previewModal || !mount) return;
        previewModal.classList.remove('hidden');
        renderQrVerificationView(mount, item.verificationId, {
          localFallbackOnly: !item.cloudSynced,
          isInlinePreview: true
        });
      };

      const btnSync = body.querySelector('#btn-qr-sync-cloud');
      if (btnSync) {
        btnSync.onclick = async () => {
          btnSync.disabled = true;
          btnSync.innerHTML = `${uiIcon('loader', 13, 'spin-icon')}<span>Menyinkronkan...</span>`;
          const payload = buildVerificationPayload({
            entry: {
              ...item,
              verificationId: item.verificationId,
              manageToken: item.manageToken,
              verificationUrl: item.verificationUrl
            },
            school,
            signerRole: activeRole
          });
          const res = await registerVerificationInCloud(payload);
          if (res.ok) {
            store.updateOutgoingLetterVerification(item.id, { cloudSynced: true });
            updateOutgoingListInPlace(container);
            renderModalContent();
            showToast('Data pengesahan surat berhasil disinkronkan ke cloud!', 'success');
          } else {
            btnSync.disabled = false;
            btnSync.innerHTML = `${uiIcon('cloud', 13)}<span>Sinkron Cloud</span>`;
            showToast(res.error || 'Gagal sinkronisasi ke cloud.', 'error');
          }
        };
      }

      const btnPushDrive = body.querySelector('#btn-qr-push-drive');
      if (btnPushDrive) {
        btnPushDrive.onclick = async () => {
          btnPushDrive.disabled = true;
          btnPushDrive.innerHTML = `${uiIcon('loader', 13, 'spin-icon')}<span>Mengunggah ke Drive...</span>`;
          try {
            let docxBase64 = '';
            if (item.documentSnapshot) {
              const qrDocModel = applySignatureModeToDocModel(item.documentSnapshot, {
                mode: 'qr',
                qrDataUrl: item.qrDataUrl,
                verificationUrl: item.verificationUrl || '',
                signerRole: item.signerRole || 'kepala_sekolah',
                signerInfo: roleInfo,
                school,
                syncSignerFields: false
              });
              const preparedModel = await prepareDocModelForDocxExport(qrDocModel);
              const blob = await renderDocx(preparedModel, 'blob');
              docxBase64 = await blobToBase64(blob);
            }
            const res = await syncDriveCloud({ mode: 'single_outgoing', outgoingId: item.id, docxBase64, unitId: resolveOutgoingUnitId(item) });
            if (res.ok && res.item) {
              store.upsertOutgoingLetterFromCloud(res.item);
              updateOutgoingListInPlace(container);
              renderModalContent();
              showToast('Arsip .docx berhasil diunggah ke Google Drive!', 'success');
            } else {
              showToast(res.error || 'Gagal mengunggah ke Google Drive.', 'warning');
              btnPushDrive.disabled = false;
              btnPushDrive.innerHTML = `${uiIcon('upload', 13)}<span>Upload .docx ke Drive</span>`;
            }
          } catch (err) {
            showToast(err.message, 'error');
            btnPushDrive.disabled = false;
            btnPushDrive.innerHTML = `${uiIcon('upload', 13)}<span>Upload .docx ke Drive</span>`;
          }
        };
      }

      wireOutgoingQrRevokeButton(body.querySelector('#btn-qr-revoke'));
      return;
    }

    if (isPendingAcc && !isSah) {
      body.innerHTML = `
        <div class="choice-status-banner choice-banner-pending" style="margin-bottom: 12px;">
          <strong style="display:flex;align-items:center;gap:8px;"><span class="acc-live-spinner acc-spinner-sm"></span> Menunggu ACC Kepala Sekolah</strong>
          <span>Pengajuan Barcode QR dari <strong>${escapeHtml(item.requestedByName || item.recordedBy || 'TU')}</strong> sedang menunggu persetujuan Kepala Sekolah. Surat tetap otomatis ter-update tanpa perlu refresh halaman.</span>
        </div>
        ${canApprove ? `
          <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:12px;">
            <button type="button" id="btn-qr-approve-acc-now" class="btn btn-primary acc-glow-btn">
              ${uiIcon('checkCircle', 14)}<span>ACC &amp; Terbitkan Barcode QR Sekarang</span>
            </button>
          </div>
        ` : ''}
      `;

      const btnApprove = body.querySelector('#btn-qr-approve-acc-now');
      if (btnApprove) {
        btnApprove.onclick = async () => {
          btnApprove.disabled = true;
          btnApprove.innerHTML = `${uiIcon('loader', 14, 'spin-icon')}<span>Meng-ACC &amp; Menerbitkan QR...</span>`;
          const res = await approveAccCloud({
            outgoingId: item.id,
            signerRole: item.signerRole || 'kepala_sekolah',
            verificationOrigin: window.location.origin
          });
          if (!res.ok || !res.item) {
            btnApprove.disabled = false;
            btnApprove.innerHTML = `${uiIcon('checkCircle', 14)}<span>ACC &amp; Terbitkan Barcode QR Sekarang</span>`;
            showToast(res.error || 'Gagal meng-ACC surat.', 'error');
            return;
          }
          store.upsertOutgoingLetterFromCloud(res.item);
          await syncFrozenPdfArchiveForApprovedOutgoing(res.item);
          if (res.syncRev) setLastKnownSyncRev(res.syncRev);
          updateOutgoingListInPlace(container);
          renderModalContent();
          showToast('Surat di-ACC Kepala Sekolah & QR aktif!', 'success');
        };
      }
      return;
    }

    body.innerHTML = `
      <div class="choice-status-banner ${isRevoked ? 'choice-banner-danger' : 'choice-banner-warn'}" style="margin-bottom: 12px;">
        <strong style="display:inline-flex;align-items:center;gap:6px;">${isRevoked ? `${uiIcon('ban', 14)}<span>Pengesahan Surat Ini Telah Dicabut</span>` : `${uiIcon('alertTriangle', 14)}<span>Surat Belum Dinyatakan SAH</span>`}</strong>
        <span>${isRevoked
          ? `Dicabut${item.revokedReason ? ` (${escapeHtml(item.revokedReason)})` : ''}. Anda dapat mengesahkannya kembali dengan memilih pejabat di bawah.`
          : 'Terbitkan pengesahan SAH dan Barcode QR sekarang, atau ajukan permintaan ACC ke Kepala Sekolah.'}</span>
      </div>
      ${roleSelectHtml}
      <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:16px;">
        <button type="button" id="btn-qr-authorize-now" class="btn btn-primary">
          ${uiIcon('shieldCheck', 14)}
          <span>${isRevoked ? 'Sahkan Ulang &amp; Aktifkan QR' : 'Nyatakan SAH &amp; Terbitkan Barcode QR'}</span>
        </button>
      </div>
    `;

    const btnAuthEl = body.querySelector('#btn-qr-authorize-now');
    const syncAuthBtnLabel = () => {
      const checked = body.querySelector('input[name="modal-out-signer-role"]:checked');
      const isDirectAllowed = checked?.dataset?.allowed !== '0';
      if (btnAuthEl) {
        btnAuthEl.innerHTML = isDirectAllowed
          ? `${uiIcon('shieldCheck', 14)}<span>${isRevoked ? 'Sahkan Ulang &amp; Aktifkan QR' : 'Nyatakan SAH &amp; Terbitkan Barcode QR'}</span>`
          : `${uiIcon('sendOut', 14)}<span>Ajukan Minta ACC Kepala Sekolah</span>`;
      }
    };
    body.querySelectorAll('input[name="modal-out-signer-role"]').forEach(r => {
      r.addEventListener('change', syncAuthBtnLabel);
    });
    syncAuthBtnLabel();

    btnAuthEl.onclick = async (e) => {
      const btnAuth = e.currentTarget;
      const checked = body.querySelector('input[name="modal-out-signer-role"]:checked');
      const selectedRole = checked?.value || activeRole;
      const isDirectAllowed = checked?.dataset?.allowed !== '0';
      btnAuth.disabled = true;

      if (!isDirectAllowed && canRequestAnyRole) {
        btnAuth.innerHTML = `${uiIcon('loader', 14, 'spin-icon')}<span>Mengirim ke Antrean ACC Kepsek...</span>`;
        const res = await requestAccCloud({ outgoingId: item.id, signerRole: selectedRole });
        if (!res.ok || !res.item) {
          btnAuth.disabled = false;
          syncAuthBtnLabel();
          showToast(res.error || 'Gagal mengajukan ACC.', 'error');
          return;
        }
        store.upsertOutgoingLetterFromCloud(res.item);
        if (res.syncRev) setLastKnownSyncRev(res.syncRev);
        updateOutgoingListInPlace(container);
        renderModalContent();
        showToast('Permintaan ACC dikirim ke Kepala Sekolah!', 'success');
        return;
      }

      btnAuth.textContent = 'Mengesahkan & Menghubungi Cloud...';
      await authorizeExistingOutgoingItem(item, selectedRole);
      updateOutgoingListInPlace(container);
      renderModalContent();
    };
  };

  renderModalContent();
  modal.classList.remove('hidden');
}

function extractRecipientNameFromHtmlFallback(rawHtml = '') {
  const plain = String(rawHtml || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/[ \t]+/g, ' ');
  const mKepada = plain.match(/Kepada\s+Yth\.?\s*[:\-]?\s*([^\n\r]{2,70})/i);
  if (mKepada?.[1]) {
    const cleaned = mKepada[1].replace(/\bdi\s+tempat\b.*$/i, '').trim();
    if (cleaned && !/^(orang\s+tua|wali)/i.test(cleaned)) return cleaned;
  }
  const mNama = plain.match(/\bNama(?:\s+Lengkap|\s+Siswa|\s+Peserta)?\s*[:\-]\s*([^\n\r]{2,70})/i);
  if (mNama?.[1]) return mNama[1].trim();
  return '';
}

export async function syncFrozenPdfArchiveForApprovedOutgoing(approvedItem) {
  if (!approvedItem || approvedItem.archiveFormat !== 'pdf' || approvedItem.hasArchivedPdf) {
    return approvedItem;
  }
  try {
    const detailed = await ensureOutgoingSnapshotLoaded(approvedItem);
    if (!detailed?.documentSnapshot) return approvedItem;
    const schoolEff = store.getEffectiveSchoolForDocument(detailed.documentSnapshot || detailed);
    const frozen = await buildFrozenOutgoingVectorPdf({
      docModel: detailed.documentSnapshot,
      qrDataUrl: detailed.qrDataUrl || '',
      qrPlacement: detailed.qrPlacement || detailed.documentSnapshot?.qrPlacement || null,
      signerRole: detailed.signerRole || 'kepala_sekolah',
      signerName: detailed.signerName || '',
      school: schoolEff,
      entryBase: detailed
    });
    if (frozen?.pdfBase64) {
      const savePdfRes = await saveOutgoingPdfCloud({
        outgoingId: detailed.id,
        pdfBase64: frozen.pdfBase64,
        archivedPdfMeta: frozen.archivedPdfMeta
      }, detailed.unitId || '');
      if (savePdfRes?.ok && savePdfRes.item) {
        store.upsertOutgoingLetterFromCloud(savePdfRes.item);
        store.saveOutgoingPdfCache(detailed.id, { pdfBase64: frozen.pdfBase64, ...frozen.archivedPdfMeta });
        if (savePdfRes.syncRev) setLastKnownSyncRev(savePdfRes.syncRev);
        return savePdfRes.item;
      }
    }
  } catch {}
  return approvedItem;
}

export function extractMailMergeRecipientGroups(item = {}, hydratedPages = []) {
  const pages = Array.isArray(hydratedPages) ? hydratedPages : [];
  const verList = Array.isArray(item.mailMergeVerifications) ? item.mailMergeVerifications : [];
  const baseSeq = Math.max(1, Number(item.sequenceNumber) || 1);
  const typeCode = String(item.typeCode || 'MM').toUpperCase();
  const byIdx = new Map();

  pages.forEach((p, idx) => {
    let rIdx = Number.isInteger(p?.recipientIndex) ? Number(p.recipientIndex) : null;
    if (rIdx === null) {
      const m = String(p?.id || '').match(/^mm-out-(\d+)-\d+$/i);
      if (m) rIdx = Math.max(0, Number(m[1]) - 1);
    }
    if (rIdx === null || Number.isNaN(rIdx)) {
      rIdx = idx;
    }
    if (!byIdx.has(rIdx)) {
      byIdx.set(rIdx, []);
    }
    byIdx.get(rIdx).push(p);
  });

  const sortedKeys = [...byIdx.keys()].sort((a, b) => a - b);
  const usedFileBases = new Map();

  return sortedKeys.map((rIdx, pos) => {
    const groupPages = byIdx.get(rIdx) || [];
    const firstPage = groupPages[0] || {};
    const verMatch = verList.find(v => Number(v?.index) === rIdx + 1) || verList[rIdx] || verList[pos] || null;
    const recipientName = String(
      firstPage.recipientName
      || verMatch?.recipientName
      || extractRecipientNameFromHtmlFallback(firstPage.html || '')
      || `Penerima_${String(pos + 1).padStart(3, '0')}`
    ).trim();
    const seqNum = baseSeq + rIdx;
    const nomorSurat = String(firstPage.nomorSurat || verMatch?.nomorSurat || item.nomorSurat || '').trim();
    const unitId = String(firstPage.targetUnitId || verMatch?.unitId || item.unitId || 'smk').trim().toLowerCase();
    const seqPad = String(seqNum).padStart(3, '0');
    const nameSlug = sanitizeFilenamePart(recipientName, `Penerima_${seqPad}`);
    let fileBase = `${seqPad}_${sanitizeFilenamePart(typeCode, 'SURAT')}_${nameSlug}`;
    const seenCount = usedFileBases.get(fileBase) || 0;
    usedFileBases.set(fileBase, seenCount + 1);
    if (seenCount > 0) {
      fileBase = `${fileBase}_${seenCount + 1}`;
    }
    return {
      recipientIndex: rIdx,
      order: pos + 1,
      sequenceNumber: seqNum,
      nomorSurat,
      recipientName,
      unitId,
      fileBase,
      pages: groupPages
    };
  });
}

export function buildOutgoingPagesDocModel({
  pages = [],
  item = {},
  baseSetup = {},
  fallbackSchool = {},
  kopGallery = [],
  titleOverride = '',
  nomorOverride = '',
  recipientOverride = ''
} = {}) {
  const allBlocks = [];
  let firstDoc = null;
  let primaryUnitSchool = fallbackSchool;
  const resolvedNomor = nomorOverride || item.nomorSurat || '';
  const resolvedTitle = titleOverride || item.title || 'SURAT DINAS';

  pages.forEach((p, idx) => {
    const pUnitId = p?.targetUnitId || item.unitId || fallbackSchool?.unitId || 'smk';
    const pSchool = resolveSchoolProfileForUnit(pUnitId, fallbackSchool || {}, kopGallery || []);
    if (idx === 0) primaryUnitSchool = pSchool;
    const pKopUrl = p?.kopImage || item.documentSnapshot?.letterData?.kopImage || pSchool.kopImage || DEFAULT_KOP_DATA_URL;
    const pShowKop = p?.showKop !== undefined
      ? Boolean(p.showKop)
      : (baseSetup.showKop !== false && (idx === 0 || Boolean(item.isCombinedMailMerge || item.showKopEachPage)));
    const pDoc = buildDocModelFromSmartPagesData({
      pages: [{ id: p?.id || `out-p-${idx + 1}`, html: String(p?.html || '<p><br></p>') }],
      schoolProfile: { ...pSchool, kopImage: pKopUrl },
      letterOptions: { ...baseSetup, showKop: pShowKop },
      meta: { title: resolvedTitle, nomorSurat: resolvedNomor }
    });
    if (!firstDoc) firstDoc = pDoc;
    if (idx > 0) {
      allBlocks.push({ type: 'pageBreak' });
    }
    if (pShowKop) {
      const kopBlk = (pDoc.blocks || []).find(b => b?.type === 'letterKop');
      if (kopBlk) {
        kopBlk.image = pKopUrl;
        kopBlk.school = { ...pSchool, kopImage: pKopUrl };
      }
    }
    allBlocks.push(...(pDoc.blocks || []));
  });

  const baseSnap = item.documentSnapshot || firstDoc || {};
  return {
    docModel: {
      ...baseSnap,
      pageSetup: baseSetup,
      paperSize: baseSetup.paperSize || baseSnap?.paperSize || 'a4',
      orientation: baseSetup.orientation || baseSnap?.orientation || 'portrait',
      customMargins: baseSetup.margins || baseSnap?.customMargins,
      fontFamily: baseSetup.fontFamily || baseSnap?.fontFamily || 'Times New Roman',
      fontSize: baseSetup.fontSize || baseSnap?.fontSize || '12',
      lineSpacing: baseSetup.lineSpacing || baseSnap?.lineSpacing || '1.15',
      headerFooter: baseSetup.headerFooter || baseSnap?.headerFooter,
      watermark: baseSetup.watermark || baseSnap?.watermark,
      pageNumberPosition: baseSetup.pageNumberPosition || baseSnap?.pageNumberPosition,
      meta: { title: resolvedTitle, nomorSurat: resolvedNomor },
      letterData: {
        ...(baseSnap.letterData || {}),
        schoolProfile: primaryUnitSchool,
        formData: {
          ...(baseSnap.letterData?.formData || {}),
          nomorSurat: resolvedNomor,
          ...(recipientOverride ? { recipientName: recipientOverride } : {})
        }
      },
      blocks: allBlocks
    },
    schoolProfile: primaryUnitSchool
  };
}

export async function exportMailMergeOutgoingZip(rawItem, { format = 'pdf' } = {}) {
  const item = await ensureOutgoingSnapshotLoaded(rawItem);
  if (!item) return null;
  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
  const stAll = store.getState();
  const hydratedSnapPages = hydrateCombinedMailMergeMedia(
    Array.isArray(item.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages : [],
    item.smartPagesSnapshot?.sharedMedia || {}
  );
  const groups = extractMailMergeRecipientGroups(item, hydratedSnapPages);
  if (groups.length === 0) {
    showToast('Tidak ada data penerima Mail Merge untuk diekspor per nama.', 'warning');
    return null;
  }

  const isPdf = format !== 'docx';
  const snapOpts = item.smartPagesSnapshot?.letterOptions || {};
  const baseSetup = item.documentSnapshot?.pageSetup || snapOpts || store.getLetterOptions() || {};
  const baseSchool = stAll.schoolProfile || school || {};
  const kopGallery = stAll.kopGallery || [];
  const safeTitle = sanitizeFilenamePart(item.title || 'Mail_Merge', 'Mail_Merge');

  const progress = createSahkanProgressController({
    title: isPdf ? 'Unduh ZIP PDF Per Nama (Mail Merge)' : 'Unduh ZIP Word .docx Per Nama (Mail Merge)',
    completeTitle: isPdf ? 'Paket ZIP PDF Siap (100%)' : 'Paket ZIP Word Siap (100%)',
    failTitle: 'Ekspor ZIP Gagal',
    subtitle: `${groups.length} berkas terpisah • ${item.title || 'Mail Merge'}`,
    steps: [
      'Memisahkan halaman per nama penerima',
      isPdf ? 'Merender PDF Vektor per nama' : 'Merender berkas Word (.docx) per nama',
      'Mengompresi & mengunduh paket .zip'
    ]
  });

  try {
    progress.update(8, `Menyiapkan ${groups.length} surat per nama penerima...`, 0);
    const workerItems = groups.map((g) => {
      const built = buildOutgoingPagesDocModel({
        pages: g.pages,
        item,
        baseSetup,
        fallbackSchool: baseSchool,
        kopGallery,
        nomorOverride: g.nomorSurat,
        recipientOverride: g.recipientName
      });
      return {
        fileName: `${g.fileBase}.${isPdf ? 'pdf' : 'docx'}`,
        docModel: built.docModel,
        options: {
          paperSize: built.docModel.paperSize,
          orientation: built.docModel.orientation,
          margins: built.docModel.customMargins,
          fontFamily: built.docModel.fontFamily,
          fontSize: built.docModel.fontSize,
          lineHeight: built.docModel.lineSpacing,
          headerFooter: built.docModel.headerFooter,
          watermark: built.docModel.watermark,
          pageNumberPosition: built.docModel.pageNumberPosition,
          signatureMode: 'manual',
          schoolProfile: built.schoolProfile
        }
      };
    });

    progress.update(20, `Merender ${workerItems.length} file ${isPdf ? 'PDF Vektor' : 'Word .docx'}...`, 1);
    const runner = isPdf ? runBatchPdfZipInWorker : runBatchDocxZipInWorker;
    const zipRes = await runner({
      items: workerItems,
      onProgress: ({ done, total, stage, detail }) => {
        if (stage === 'compress') {
          progress.update(92, detail || 'Mengompresi paket arsip ZIP...', 2);
        } else {
          const pct = 20 + Math.round((done / Math.max(1, total)) * 70);
          progress.update(pct, detail || `Memproses ${done} dari ${total} surat...`, 1);
        }
      }
    });

    const zipName = `${safeTitle}_${groups.length}_${isPdf ? 'PDF' : 'Word'}_Per_Nama.zip`;
    if (zipRes?.blob && typeof document !== 'undefined') {
      downloadFile(zipRes.blob, zipName, 'application/zip');
    }
    const kb = Math.max(1, Math.round((zipRes?.sizeBytes || 0) / 1024));
    await progress.complete(`✓ ${groups.length} file ${isPdf ? 'PDF Vektor' : '.docx'} dikemas dalam "${zipName}" (${kb} KB).`);
    showToast(`✓ Berhasil mengunduh "${zipName}" berisi ${groups.length} file per nama.`, 'success');
    return { zipName, fileCount: groups.length, ...zipRes };
  } catch (err) {
    await progress.fail(err?.message || 'Gagal menyusun paket ZIP.');
    showToast(err?.message || 'Gagal membuat ZIP per nama.', 'error');
    return null;
  }
}

export async function exportSingleMailMergeGroupToPdf(item, group, { autoDownload = true } = {}) {
  const stAll = store.getState();
  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
  const snapOpts = item.smartPagesSnapshot?.letterOptions || {};
  const baseSetup = item.documentSnapshot?.pageSetup || snapOpts || store.getLetterOptions() || {};
  const built = buildOutgoingPagesDocModel({
    pages: group.pages,
    item,
    baseSetup,
    fallbackSchool: stAll.schoolProfile || school || {},
    kopGallery: stAll.kopGallery || [],
    nomorOverride: group.nomorSurat,
    recipientOverride: group.recipientName
  });
  const pdfName = `${group.fileBase}.pdf`;
  const res = await exportDocModelToVectorPdf({
    docModel: built.docModel,
    fileName: pdfName,
    paperSize: built.docModel.paperSize,
    orientation: built.docModel.orientation,
    margins: built.docModel.customMargins,
    fontFamily: built.docModel.fontFamily,
    fontSize: built.docModel.fontSize,
    lineHeight: built.docModel.lineSpacing,
    headerFooter: built.docModel.headerFooter,
    watermark: built.docModel.watermark,
    pageNumberPosition: built.docModel.pageNumberPosition,
    signatureMode: 'manual',
    schoolProfile: built.schoolProfile,
    autoDownload
  });
  if (autoDownload) {
    const kb = Math.max(1, Math.round((res?.sizeBytes || 0) / 1024));
    showToast(`✓ PDF "${pdfName}" (${kb} KB) diunduh.`, 'success');
  }
  return { pdfName, ...res };
}

export async function openMailMergeOutgoingExportModal(rawItem) {
  const item = await ensureOutgoingSnapshotLoaded(rawItem);
  if (!item) return;

  const hydratedSnapPages = hydrateCombinedMailMergeMedia(
    Array.isArray(item.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages : [],
    item.smartPagesSnapshot?.sharedMedia || {}
  );
  const groups = extractMailMergeRecipientGroups(item, hydratedSnapPages);

  document.getElementById('modal-mm-outgoing-export')?.remove();
  const overlay = document.createElement('div');
  overlay.id = 'modal-mm-outgoing-export';
  overlay.className = 'modal-overlay';
  overlay.style.zIndex = '10085';

  const renderGroupRows = (query = '') => {
    const q = String(query || '').trim();
    const filtered = !q
      ? groups
      : smartSearchAndRank(groups, q, g => [
          { value: g.recipientName || '', weight: 4.5, isPrimary: true },
          { value: g.nomorSurat || '', weight: 3.0 },
          { value: g.fileBase || '', weight: 2.0 }
        ]).map(x => x.item);
    if (filtered.length === 0) {
      return '<div style="padding:18px;text-align:center;color:#64748b;font-size:12.5px;">Tidak ada penerima yang cocok.</div>';
    }
    return filtered.map((g) => `
      <div class="mm-out-rec-row" style="display:flex;align-items:center;justify-content:space-between;gap:10px;padding:8px 10px;border-bottom:1px solid #f1f5f9;">
        <div style="min-width:0;flex:1;">
          <div style="font-size:12.5px;font-weight:700;color:#0f172a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">
            #${String(g.sequenceNumber).padStart(3, '0')} — ${escapeHtml(g.recipientName)}
          </div>
          <div style="font-size:11px;color:#64748b;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">
            ${escapeHtml(g.fileBase)}.pdf${g.nomorSurat ? ` • ${escapeHtml(g.nomorSurat)}` : ''}
          </div>
        </div>
        <button type="button" class="btn btn-sm btn-secondary btn-mm-out-single-pdf" data-ridx="${g.recipientIndex}" title="Unduh 1 file PDF khusus untuk ${escapeHtml(g.recipientName)}">
          ${uiIcon('filePdf', 12)}<span>Unduh PDF</span>
        </button>
      </div>
    `).join('');
  };

  overlay.innerHTML = `
    <div class="modal-card" style="max-width:640px;width:95%;max-height:90vh;display:flex;flex-direction:column;">
      <div class="modal-header" style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e2e8f0;">
        <div>
          <h3 style="margin:0;font-size:16px;color:#0f172a;">📦 Unduh Mail Merge — PDF &amp; ZIP Per Nama</h3>
          <div style="font-size:12px;color:#64748b;margin-top:2px;">${escapeHtml(item.title)} • ${groups.length || item.mergeCount || 0} penerima</div>
        </div>
        <button type="button" id="btn-close-mm-out-export" class="btn btn-sm btn-secondary">${uiIcon('x', 13)}<span>Tutup</span></button>
      </div>
      <div style="padding:14px 0;display:grid;gap:10px;overflow-y:auto;">
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(175px,1fr));gap:8px;">
          <button type="button" id="btn-mm-out-zip-pdf" class="btn btn-primary" style="display:flex;flex-direction:column;align-items:flex-start;gap:2px;padding:10px 12px;text-align:left;height:auto;">
            <span style="font-size:13px;font-weight:800;">📦 ZIP PDF (Per Nama)</span>
            <span style="font-size:11px;opacity:0.9;font-weight:500;">${groups.length} file PDF terpisah dalam 1 .zip</span>
          </button>
          <button type="button" id="btn-mm-out-merged-pdf" class="btn btn-secondary" style="display:flex;flex-direction:column;align-items:flex-start;gap:2px;padding:10px 12px;text-align:left;height:auto;">
            <span style="font-size:13px;font-weight:800;">📄 1 PDF Gabungan</span>
            <span style="font-size:11px;color:#475569;font-weight:500;">Semua surat digabung 1 berkas .pdf</span>
          </button>
          <button type="button" id="btn-mm-out-zip-docx" class="btn btn-success" style="display:flex;flex-direction:column;align-items:flex-start;gap:2px;padding:10px 12px;text-align:left;height:auto;">
            <span style="font-size:13px;font-weight:800;">📝 ZIP Word (.docx Per Nama)</span>
            <span style="font-size:11px;opacity:0.92;font-weight:500;">${groups.length} file .docx terpisah dalam 1 .zip</span>
          </button>
        </div>

        <div style="border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;background:#ffffff;">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;padding:8px 12px;background:#f8fafc;border-bottom:1px solid #e2e8f0;flex-wrap:wrap;">
            <strong style="font-size:12.5px;color:#0f172a;">Unduh Satuan Per Nama / Per File PDF (${groups.length} Orang)</strong>
            <input type="search" id="mm-out-export-search" class="form-control" placeholder="Cari nama atau nomor..." style="max-width:220px;height:30px;font-size:12px;">
          </div>
          <div id="mm-out-rec-list" style="max-height:260px;overflow-y:auto;">
            ${renderGroupRows('')}
          </div>
        </div>
      </div>
    </div>
  `;
  document.body.appendChild(overlay);

  const closeModal = () => overlay.remove();
  overlay.querySelector('#btn-close-mm-out-export').onclick = closeModal;
  overlay.addEventListener('click', (e) => {
    if (e.target === overlay) closeModal();
  });

  const bindSingleButtons = () => {
    overlay.querySelectorAll('.btn-mm-out-single-pdf').forEach((btn) => {
      btn.onclick = async () => {
        const rIdx = Number(btn.dataset.ridx);
        const grp = groups.find(g => g.recipientIndex === rIdx);
        if (!grp) return;
        btn.disabled = true;
        const oldHtml = btn.innerHTML;
        btn.textContent = 'Membuat PDF...';
        try {
          await exportSingleMailMergeGroupToPdf(item, grp, { autoDownload: true });
        } finally {
          btn.disabled = false;
          btn.innerHTML = oldHtml;
        }
      };
    });
  };
  bindSingleButtons();

  overlay.querySelector('#mm-out-export-search').addEventListener('input', (e) => {
    const listEl = overlay.querySelector('#mm-out-rec-list');
    if (listEl) {
      listEl.innerHTML = renderGroupRows(e.target.value || '');
      bindSingleButtons();
    }
  });

  overlay.querySelector('#btn-mm-out-zip-pdf').onclick = async () => {
    closeModal();
    await exportMailMergeOutgoingZip(item, { format: 'pdf' });
  };
  overlay.querySelector('#btn-mm-out-merged-pdf').onclick = async () => {
    closeModal();
    await exportOutgoingItemToPdf(item);
  };
  overlay.querySelector('#btn-mm-out-zip-docx').onclick = async () => {
    closeModal();
    await exportMailMergeOutgoingZip(item, { format: 'docx' });
  };
}

export async function downloadOutgoingItem(rawItem, { mode = 'manual' } = {}) {
  const item = await ensureOutgoingSnapshotLoaded(rawItem);
  if (!item) return;
  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
  const isSah = (item.verificationStatus === 'sah' || item.isVerifiedSah) && item.verificationStatus !== 'revoked';
  const signerInfo = buildSignerSelectionInfo(school, item.signerRole || 'kepala_sekolah', {
    signerName: item.signerName,
    signerTitle: item.signerTitle,
    signerNip: item.signerNip,
    signerRank: item.signerRank
  });

  const hydratedSnapPages = hydrateCombinedMailMergeMedia(
    Array.isArray(item.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages : [],
    item.smartPagesSnapshot?.sharedMedia || {}
  );
  const hasDocBlocks = Boolean(item.documentSnapshot && Array.isArray(item.documentSnapshot.blocks) && item.documentSnapshot.blocks.length > 0);

  if ((item.isCombinedMailMerge || !hasDocBlocks) && hydratedSnapPages.length > 0) {
    showToast(`Menyusun berkas .docx (${hydratedSnapPages.length} halaman gabungan)...`, 'info');
    try {
      const snapOpts = item.smartPagesSnapshot?.letterOptions || {};
      const stAll = store.getState();
      const baseSetup = item.documentSnapshot?.pageSetup || snapOpts || store.getLetterOptions() || {};
      const builtCombined = buildOutgoingPagesDocModel({
        pages: hydratedSnapPages,
        item,
        baseSetup,
        fallbackSchool: stAll.schoolProfile || school || {},
        kopGallery: stAll.kopGallery || []
      });
      const sigAppliedModel = (!item.isCombinedMailMerge && mode === 'qr' && isSah && item.qrDataUrl)
        ? applySignatureModeToDocModel(builtCombined.docModel, {
            mode: 'qr',
            qrDataUrl: item.qrDataUrl,
            verificationUrl: item.verificationUrl || '',
            signerRole: item.signerRole || 'kepala_sekolah',
            signerInfo,
            school,
            syncSignerFields: false
          })
        : (!item.isCombinedMailMerge ? applySignatureModeToDocModel(builtCombined.docModel, { mode: 'manual' }) : builtCombined.docModel);
      const exportModel = await prepareDocModelForDocxExport(sigAppliedModel);
      const blob = await renderDocx(exportModel, 'blob');
      const fileName = buildDocumentDownloadFilename({
        kind: 'outgoing',
        sequenceNumber: item.sequenceNumber,
        typeCode: item.typeCode,
        title: item.title,
        perihal: item.perihal,
        recipientName: item.recipientName,
        tanggalSurat: item.tanggalSurat,
        unitId: school?.unitId,
        schoolProfile: school
      });
      downloadFile(blob, fileName);
      showToast(`Berkas ${fileName} berhasil diunduh.`, 'success');
      return;
    } catch (err) {
      showToast(`Gagal mengunduh: ${err.message}`, 'error');
      return;
    }
  }

  if (item.documentSnapshot) {
    const finalModel = mode === 'qr' && isSah && item.qrDataUrl
      ? applySignatureModeToDocModel(item.documentSnapshot, {
          mode: 'qr',
          qrDataUrl: item.qrDataUrl,
          verificationUrl: item.verificationUrl || '',
          signerRole: item.signerRole || 'kepala_sekolah',
          signerInfo,
          school,
          syncSignerFields: false
        })
      : applySignatureModeToDocModel(item.documentSnapshot, { mode: 'manual' });

    showToast(`Menyusun berkas .docx (${mode === 'qr' ? 'pakai Barcode QR' : 'kosongan TTD manual'}) untuk "${item.title}"...`, 'info');
    try {
      const exportModel = await prepareDocModelForDocxExport(finalModel);
      const blob = await renderDocx(exportModel, 'blob');
      const fileName = buildDocumentDownloadFilename({
        kind: 'outgoing',
        sequenceNumber: item.sequenceNumber,
        typeCode: item.typeCode,
        title: item.title,
        perihal: item.perihal,
        recipientName: item.recipientName,
        tanggalSurat: item.tanggalSurat,
        unitId: school?.unitId,
        schoolProfile: school
      });
      downloadFile(blob, fileName);
      showToast(`Berkas ${fileName} berhasil diunduh.`, 'success');
      return;
    } catch (err) {
      showToast(`Gagal mengunduh: ${err.message}`, 'error');
      return;
    }
  }
  if (item.uploadedDocx && item.uploadedDocx.rawBytes) {
    showToast(`Menyusun berkas .docx untuk "${item.title}"...`, 'info');
    try {
      const { applyCanvasEditsToDocx } = await import('../docx/patch.js');
      const patchedBlob = await applyCanvasEditsToDocx(item.uploadedDocx.rawBytes, item.uploadedDocx.paragraphs || [], { outputType: 'blob' });
      const fileName = buildDocumentDownloadFilename({
        kind: 'outgoing',
        sequenceNumber: item.sequenceNumber,
        typeCode: item.typeCode,
        title: item.title,
        perihal: item.perihal,
        recipientName: item.recipientName,
        tanggalSurat: item.tanggalSurat,
        unitId: school?.unitId,
        schoolProfile: school
      });
      downloadFile(patchedBlob, fileName);
      showToast(`Berkas ${fileName} berhasil diunduh.`, 'success');
      return;
    } catch (err) {
      showToast(`Gagal mengunduh: ${err.message}`, 'error');
      return;
    }
  }
  showToast('Snapshot dokumen tidak tersedia untuk item ini.', 'warning');
}

export async function exportOutgoingItemToPdf(rawItem, { autoDownload = true, silent = false } = {}) {
  const item = await ensureOutgoingSnapshotLoaded(rawItem);
  if (!item) return null;
  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item);
  const fallbackPdfName = buildDocumentDownloadFilename({
    kind: 'outgoing',
    sequenceNumber: item.sequenceNumber,
    typeCode: item.typeCode,
    title: item.title,
    perihal: item.perihal,
    recipientName: item.recipientName,
    tanggalSurat: item.tanggalSurat,
    unitId: school?.unitId,
    schoolProfile: school
  }).replace(/\.docx$/i, '.pdf');

  if (item.archivedPdfBase64) {
    const frozenBlob = base64ToPdfBlob(item.archivedPdfBase64);
    if (frozenBlob) {
      const pdfName = item.archivedPdfFileName || fallbackPdfName;
      if (autoDownload) {
        downloadFile(frozenBlob, pdfName, 'application/pdf');
        if (!silent) {
          const kb = Math.max(1, Math.round(frozenBlob.size / 1024));
          showToast(`✓ Arsip PDF Tetap 1:1 "${pdfName}" (${kb} KB) berhasil diunduh.`, 'success');
        }
      }
      return {
        pdfName,
        blob: frozenBlob,
        data: frozenBlob,
        pageCount: Number(item.archivedPdfPageCount) || 1,
        sizeBytes: frozenBlob.size
      };
    }
  }

  const isSah = (item.verificationStatus === 'sah' || item.isVerifiedSah) && item.verificationStatus !== 'revoked';
  const doc = item.documentSnapshot || {};
  const snapOpts = item.smartPagesSnapshot?.letterOptions || {};
  const defaultOpts = store.getLetterOptions();
  const paperSize = String(doc?.paperSize || doc?.pageSetup?.paperSize || snapOpts.paperSize || defaultOpts.paperSize || 'a4').toLowerCase();
  const orientation = String(doc?.orientation || doc?.pageSetup?.orientation || snapOpts.orientation || defaultOpts.orientation || 'portrait').toLowerCase();
  const html = renderReadOnlyDocumentHtml(item, {
    signatureMode: (isSah && item.qrDataUrl && !item.isCombinedMailMerge) ? 'qr' : 'manual',
    isForPrint: true
  });
  const parser = document.createElement('div');
  parser.innerHTML = html;
  const sheetHtmlList = [...parser.querySelectorAll('.smart-paper-sheet')].map((sh) => ({
    html: sh.outerHTML,
    paperSize,
    orientation
  }));
  if (sheetHtmlList.length === 0) {
    if (!silent) showToast('Halaman dokumen kosong dan tidak dapat dieskpor ke PDF.', 'warning');
    return null;
  }

  const pdfName = buildDocumentDownloadFilename({
    kind: 'outgoing',
    sequenceNumber: item.sequenceNumber,
    typeCode: item.typeCode,
    title: item.title,
    perihal: item.perihal,
    recipientName: item.recipientName,
    tanggalSurat: item.tanggalSurat,
    unitId: school?.unitId,
    schoolProfile: school
  }).replace(/\.docx$/i, '.pdf');

  const progress = (!silent && autoDownload && sheetHtmlList.length > 4)
    ? createSahkanProgressController({
        title: 'Menyusun Berkas PDF Surat Keluar',
        completeTitle: 'Berkas PDF Siap (100%)',
        failTitle: 'Ekspor PDF Gagal',
        subtitle: `${sheetHtmlList.length} halaman • ${item.title || 'Surat'}`,
        steps: [
          'Memproses tata letak halaman',
          'Merender lembaran ke PDF',
          'Mengunduh berkas PDF'
        ]
      })
    : null;

  try {
    if (progress) progress.update(10, `Menyusun ${sheetHtmlList.length} halaman ke PDF...`, 1);
    else if (!silent) showToast(`Menyusun berkas PDF Vektor (${sheetHtmlList.length} halaman)...`, 'info');
    if (!item.isCombinedMailMerge && doc && Array.isArray(doc.blocks) && doc.blocks.length > 0) {
      const resolvedMargins = doc?.pageSetup?.margins || doc?.letterData?.options?.margins || snapOpts.margins || doc?.customMargins || defaultOpts.margins;
      const resolvedFontFamily = doc?.fontFamily || doc?.pageSetup?.fontFamily || doc?.letterData?.options?.fontFamily || snapOpts.fontFamily || defaultOpts.fontFamily;
      const resolvedFontSize = doc?.fontSize || doc?.pageSetup?.fontSize || doc?.letterData?.options?.fontSize || snapOpts.fontSize || defaultOpts.fontSize;
      const resolvedLineHeight = doc?.lineSpacing || doc?.pageSetup?.lineSpacing || doc?.letterData?.options?.lineSpacing || snapOpts.lineSpacing || defaultOpts.lineSpacing;
      const res = await exportDocModelToVectorPdf({
        docModel: doc,
        fileName: pdfName,
        paperSize,
        orientation,
        margins: resolvedMargins,
        fontFamily: resolvedFontFamily,
        fontSize: resolvedFontSize,
        lineHeight: resolvedLineHeight,
        pageNumberPosition: doc?.pageNumberPosition || snapOpts.pageNumberPosition || defaultOpts.pageNumberPosition,
        headerFooter: doc?.headerFooter || doc?.pageSetup?.headerFooter || snapOpts.headerFooter || defaultOpts.headerFooter,
        watermark: doc?.watermark || doc?.pageSetup?.watermark || snapOpts.watermark || defaultOpts.watermark,
        qrDataUrl: isSah ? (item.qrDataUrl || '') : '',
        qrPlacement: isSah ? (item.qrPlacement || doc?.qrPlacement || null) : null,
        signatureMode: (isSah && item.qrDataUrl) ? 'qr' : 'manual',
        signerRole: item.signerRole || 'kepala_sekolah',
        signerName: item.signerName || '',
        schoolProfile: school,
        autoDownload
      });
      const kb = Math.max(1, Math.round(res.sizeBytes / 1024));
      if (progress) await progress.complete(`✓ PDF Vektor ${res.pageCount} halaman (${kb} KB) selesai diunduh!`);
      if (!silent) showToast(`✓ PDF Vektor ${pdfName} (${res.pageCount} halaman, ${kb} KB) berhasil diunduh.`, 'success');
      return { pdfName, ...res };
    }
    const res = await exportPaperSheetsToPdf({
      sheetHtmlList,
      paperSize,
      orientation,
      fileName: pdfName,
      scale: sheetHtmlList.length > 50 ? 1.35 : 1.5,
      autoDownload,
      onProgress: progress
        ? ({ done, total }) => {
            progress.update(10 + Math.round((done / Math.max(1, total)) * 85), `Merender halaman ${done}/${total}...`, done >= total ? 2 : 1);
          }
        : null
    });
    if (progress) await progress.complete(`✓ PDF ${res.pageCount} halaman selesai diunduh!`);
    if (!silent) showToast(`✓ Berkas ${pdfName} (${res.pageCount} halaman) berhasil diunduh.`, 'success');
    return { pdfName, ...res };
  } catch (err) {
    if (progress) await progress.fail(`Gagal membuat PDF: ${err.message || 'kesalahan'}`);
    if (!silent) showToast(`Gagal mengekspor PDF: ${err.message}`, 'error');
    return null;
  }
}

function cloneOutgoingItem(item) {
  const hasDoc = Boolean(item?.documentSnapshot?.blocks?.length);
  const hydratedClonePages = hydrateCombinedMailMergeMedia(
    Array.isArray(item?.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages : [],
    item?.smartPagesSnapshot?.sharedMedia || {}
  );
  let fallbackDocModel = null;
  if (!hasDoc && hydratedClonePages.length > 0) {
    const school = store.getEffectiveSchoolForDocument(item) || store.getSchoolProfile();
    fallbackDocModel = buildDocModelFromSmartPagesData({
      pages: hydratedClonePages,
      schoolProfile: school,
      letterOptions: item.smartPagesSnapshot.letterOptions || store.getLetterOptions(),
      meta: { title: item.title, nomorSurat: item.nomorSurat }
    });
  }
  if (store.cloneOutgoingToNewDraft(item.id, { targetEditor: 'smart', fallbackDocModel })) {
    showToast(`✓ Isi surat "${item.title}" disalin ke Editor Word Pro sebagai draf baru (arsip lama tetap terkunci).`, 'success');
    const targetTab = document.querySelector('.nav-tab[data-tab="smart-canvas"]');
    if (targetTab) targetTab.click();
  } else {
    showToast('Snapshot isi surat tidak tersedia untuk disalin.', 'warning');
  }
}

function syncSmartNomorInHtml(html = '', nomorSurat = '') {
  const clean = String(nomorSurat || '').trim();
  if (!clean || !html) return html;
  const fullNomor = /^nomor\s*:/i.test(clean) ? clean : `Nomor: ${clean}`;
  return String(html).replace(
    /(<(?:p|div)[^>]*data-smart-role=["']nomor["'][^>]*>)([\s\S]*?)(<\/(?:p|div)>)/i,
    (_, openTag, _old, closeTag) => `${openTag}${escapeHtmlText(fullNomor)}${closeTag}`
  );
}

function pageHtmlHasVisibleContent(html = '') {
  const raw = String(html || '').trim();
  if (!raw) return false;
  if (/<(img|table|svg|canvas|hr|object|iframe)\b/i.test(raw)) return true;
  const textOnly = raw
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return textOnly.length > 0;
}

function buildUploadedDocxFallbackPages(uploadedDocx = null, item = {}) {
  const paras = Array.isArray(uploadedDocx?.paragraphs) ? uploadedDocx.paragraphs : [];
  const validLines = paras
    .map(p => String(p?.text ?? p?.editedText ?? p ?? '').trim())
    .filter(Boolean);
  if (validLines.length === 0) return [];

  const html = validLines.map((line, idx) => {
    const cleanLine = escapeHtmlText(line);
    if (idx === 0 && line.length <= 80 && line === line.toUpperCase()) {
      return `<h2 class="smart-doc-title" data-smart-role="title" style="text-align: center;">${cleanLine}</h2>`;
    }
    if (/^nomor\s*:/i.test(line)) {
      return `<p class="smart-doc-nomor" data-smart-role="nomor" style="text-align: center;">${escapeHtmlText(item.nomorSurat ? `Nomor: ${item.nomorSurat}` : line)}</p>`;
    }
    return `<p>${cleanLine}</p>`;
  }).join('\n');

  return [{ id: 'out-docx-fallback-1', html }];
}

function calibrateOutgoingQrStages(rootEl, item) {
  if (!rootEl || !item) return;
  const isSah = (item.verificationStatus === 'sah' || item.isVerifiedSah) && item.verificationStatus !== 'revoked';
  if (!isSah || !item.qrDataUrl) return;
  const rawPlacement = item.qrPlacement || item.documentSnapshot?.qrPlacement || null;
  if (rawPlacement?.customPositioned) return;

  const stages = [...rootEl.querySelectorAll('.floating-qr-stage')];
  if (stages.length === 0) return;
  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item) || store.getState().schoolProfile || {};
  const basePlacement = rawPlacement
    ? normalizeQrPlacement(rawPlacement, stages.length)
    : findPreferredSignatureQrPlacement(item.documentSnapshot, stages.length, school);
  const targetSizePx = Math.max(76, Number(basePlacement.sizePx) || 94);
  const sizedBasePlacement = { ...basePlacement, sizePx: targetSizePx };
  const calibrated = calibratePlacementFromDom(stages, sizedBasePlacement, targetSizePx, {
    docModel: item.documentSnapshot || null,
    school,
    preserveExplicitSize: Boolean(rawPlacement?.sizePx)
  });
  const html = buildFloatingQrElementHtml({
    qrDataUrl: item.qrDataUrl,
    placement: calibrated,
    signerRole: item.signerRole || 'kepala_sekolah',
    principalName: school.principalName || '',
    signerName: item.signerName || '',
    school,
    interactive: false,
    pageCount: stages.length
  });
  stages.forEach((stage, idx) => {
    stage.innerHTML = idx === calibrated.pageIndex ? html : '';
  });
}

export function syncOutgoingPreviewContainer(modalBody, item) {
  if (!modalBody) return;
  const sheets = [...modalBody.querySelectorAll('.outgoing-sheet-zoom-slot')];
  if (sheets.length > 0) {
    const firstPaper = sheets[0].querySelector('.smart-paper-sheet');
    const modalBodyRectW = modalBody.clientWidth || modalBody.getBoundingClientRect().width || 760;
    const basePaperW = firstPaper?.offsetWidth && firstPaper.offsetWidth < 3000 ? firstPaper.offsetWidth : 794;
    const sheetWidthPx = basePaperW;
    const modalCard = modalBody.closest('.modal-card');
    const rectW = modalBody.getBoundingClientRect ? modalBody.getBoundingClientRect().width : 0;
    const cardInnerW = modalCard?.clientWidth ? Math.max(260, modalCard.clientWidth - 48) : 0;
    const viewportW = typeof window !== 'undefined' ? Math.max(280, window.innerWidth - 72) : 760;
    const measuredW = modalBodyRectW >= 320
      ? modalBodyRectW
      : (rectW >= 320 ? rectW : (cardInnerW >= 320 ? cardInnerW : Math.min(880, viewportW)));
    const availW = Math.max(260, measuredW - 28);
    const scale = Math.min(1, Math.max(0.35, Number((availW / sheetWidthPx).toFixed(3))));
    const stack = modalBody.querySelector('.outgoing-preview-stack');
    if (stack) stack.style.setProperty('--prev-scale', String(scale));
    sheets.forEach((slot) => {
      const paper = slot.querySelector('.smart-paper-sheet');
      const pw = paper?.offsetWidth && paper.offsetWidth < 3000 ? paper.offsetWidth : sheetWidthPx;
      const ph = paper?.offsetHeight && paper.offsetHeight < 3000 ? paper.offsetHeight : Math.round(pw * 1.414);
      slot.style.width = `${Math.round(pw * scale)}px`;
      slot.style.height = `${Math.round(ph * scale)}px`;
      if (paper) {
        paper.style.transform = `scale(${scale})`;
        paper.style.transformOrigin = 'top left';
        paper.style.margin = '0';
      }
    });
  }
  calibrateOutgoingQrStages(modalBody, item);
}

export function renderReadOnlyDocumentHtml(item, { signatureMode = 'auto', isForPrint = false, firstPageOnly = false } = {}) {
  const doc = item.documentSnapshot;
  const school = store.getEffectiveSchoolForDocument(doc || item) || store.getState().schoolProfile || {};
  const signerInfo = buildSignerSelectionInfo(school, item.signerRole || 'kepala_sekolah');
  const isSah = (item.verificationStatus === 'sah' || item.isVerifiedSah) && item.verificationStatus !== 'revoked';
  const showQr = Boolean(item.qrDataUrl && isSah && (signatureMode === 'qr' || (signatureMode === 'auto' && !isForPrint)));

  const snapOpts = item.smartPagesSnapshot?.letterOptions || {};
  const defaultOpts = store.getLetterOptions();
  const paperSize = String(doc?.paperSize || doc?.pageSetup?.paperSize || snapOpts.paperSize || defaultOpts.paperSize || 'a4').toLowerCase();
  const orientation = String(doc?.orientation || doc?.pageSetup?.orientation || snapOpts.orientation || defaultOpts.orientation || 'portrait').toLowerCase();
  const rawMargins = doc?.pageSetup?.margins || doc?.letterData?.options?.margins || snapOpts.margins || doc?.customMargins || defaultOpts.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
  const margins = {
    top: normalizeMarginToCm(rawMargins.top, 2.0),
    bottom: normalizeMarginToCm(rawMargins.bottom, 2.0),
    left: normalizeMarginToCm(rawMargins.left, 2.5),
    right: normalizeMarginToCm(rawMargins.right, 2.0)
  };
  const fontFamily = doc?.fontFamily || doc?.pageSetup?.fontFamily || doc?.letterData?.options?.fontFamily || snapOpts.fontFamily || defaultOpts.fontFamily || 'Times New Roman';
  const fontSize = doc?.fontSize || doc?.pageSetup?.fontSize || doc?.letterData?.options?.fontSize || snapOpts.fontSize || defaultOpts.fontSize || '12';
  const lineSpacing = doc?.lineSpacing || doc?.pageSetup?.lineSpacing || doc?.letterData?.options?.lineSpacing || snapOpts.lineSpacing || defaultOpts.lineSpacing || '1.15';
  const paragraphSpacing = doc?.paragraphSpacing ?? doc?.pageSetup?.paragraphSpacing ?? doc?.letterData?.options?.paragraphSpacing ?? snapOpts.paragraphSpacing ?? defaultOpts.paragraphSpacing ?? '6';
  const hf = normalizeHeaderFooter(doc?.headerFooter || doc?.pageSetup?.headerFooter || snapOpts.headerFooter || defaultOpts.headerFooter);
  const wm = normalizeWatermark(doc?.watermark || doc?.pageSetup?.watermark || snapOpts.watermark || defaultOpts.watermark);
  const hasDocKop = Array.isArray(doc?.blocks) ? doc.blocks.some(b => b?.type === 'letterKop') : true;
  const showKop = snapOpts.showKop !== undefined ? snapOpts.showKop !== false : (doc?.letterData?.options?.showKop !== undefined ? doc.letterData.options.showKop !== false : hasDocKop);
  const kopBlock = (doc?.blocks || []).find(b => b?.type === 'letterKop');
  const kopUrl = kopBlock?.image || doc?.letterData?.kopImage || school.kopImage || DEFAULT_KOP_DATA_URL;
  const dims = computePrintableDimsMm({ paperSize, orientation, margins });

  const rawSnapPages = Array.isArray(item.smartPagesSnapshot?.pages) ? item.smartPagesSnapshot.pages : [];
  const snapToHydrate = firstPageOnly ? rawSnapPages.slice(0, 1) : rawSnapPages;
  const smartSnapPages = hydrateCombinedMailMergeMedia(
    snapToHydrate,
    item.smartPagesSnapshot?.sharedMedia || {}
  );
  const smartSnapHasContent = smartSnapPages.some(p => pageHtmlHasVisibleContent(p?.html));

  let pages = [];
  if (smartSnapPages.length > 0 && smartSnapHasContent) {
    pages = smartSnapPages.map((p, idx) => ({
      ...p,
      html: (idx === 0 && item.nomorSurat && !item.isCombinedMailMerge)
        ? syncSmartNomorInHtml(p.html || '', item.nomorSurat)
        : (p.html || '<p><br></p>')
    }));
  } else if (doc && Array.isArray(doc.blocks) && doc.blocks.length > 0) {
    const clonedDoc = JSON.parse(JSON.stringify(doc));
    const tBlock = clonedDoc.blocks.find(b => b?.type === 'letterTitle');
    if (tBlock && item.nomorSurat) {
      tBlock.nomor = /^nomor\s*:/i.test(item.nomorSurat) ? item.nomorSurat : `Nomor: ${item.nomorSurat}`;
    }
    const modelPages = docModelToSmartPages(clonedDoc, school).pages || [];
    if (modelPages.some(p => pageHtmlHasVisibleContent(p?.html))) {
      pages = modelPages;
    }
  }

  if (pages.length === 0 && item.uploadedDocx) {
    pages = buildUploadedDocxFallbackPages(item.uploadedDocx, item);
  }

  if (pages.length === 0) {
    const fallbackSig = `
      <table class="smart-sig-table" data-smart-role="signature">
        <tbody>
          <tr>
            <td class="smart-sig-spacer"></td>
            <td class="smart-sig-cell">
              ${escapeHtmlText(school.city || 'Garut')}, ${escapeHtmlText(item.tanggalSurat || '')}<br>
              ${escapeHtmlText(item.signerTitle || signerInfo.signerTitle)}<br><br><br><br>
              <strong><u>${escapeHtmlText(item.signerName || signerInfo.signerName)}</u></strong><br>
              ${escapeHtmlText(formatSignerNipLine(item.signerNip || signerInfo.signerNip))}
            </td>
          </tr>
        </tbody>
      </table>
    `;
    pages = [{
      id: 'out-fallback-1',
      html: `
        <h2 class="smart-doc-title" data-smart-role="title" style="text-align: center;">${escapeHtmlText(item.title)}</h2>
        <p class="smart-doc-nomor" data-smart-role="nomor" style="text-align: center;">Nomor: ${escapeHtmlText(item.nomorSurat)}</p>
        <p><strong>Atas Nama / Penerima:</strong> ${escapeHtmlText(item.recipientName)}</p>
        <p>${escapeHtmlText(item.summary || '-')}</p>
        ${fallbackSig}
      `
    }];
  }

  const totalPageCount = Math.max(
    Number(item.snapshotPageCount) || 0,
    Number(item.archivedPdfPageCount) || 0,
    rawSnapPages.length,
    pages.length,
    1
  );
  const renderedPages = firstPageOnly ? pages.slice(0, 1) : pages;

  const rawPlacement = item.qrPlacement || doc?.qrPlacement || null;
  const placement = rawPlacement
    ? normalizeQrPlacement(rawPlacement, totalPageCount)
    : findPreferredSignatureQrPlacement(doc, totalPageCount, school);

  const pagesHtml = renderedPages.map((page, idx) => {
    const qrHtml = showQr && placement.pageIndex === idx
      ? buildFloatingQrElementHtml({
          qrDataUrl: item.qrDataUrl,
          placement,
          signerRole: item.signerRole || 'kepala_sekolah',
          principalName: school.principalName || '',
          signerName: item.signerName || signerInfo.signerName,
          school,
          interactive: false,
          pageCount: totalPageCount
        })
      : '';

    const suppressFirstHf = idx === 0 && !hf.showOnFirstPage;
    const wmHtml = (wm.enabled && wm.text)
      ? `<div class="sheet-watermark-layer no-edit" aria-hidden="true" style="color:${escapeHtmlText(wm.color || '#94A3B8')};opacity:${Number(wm.opacity ?? 0.16)};">${escapeHtmlText(wm.text)}</div>`
      : '';
    const hdrHtml = (hf.headerText && !suppressFirstHf)
      ? `<div class="sheet-custom-header no-edit" aria-hidden="true" style="text-align:${escapeHtmlText(hf.headerAlign || 'right')};">${escapeHtmlText(hf.headerText)}</div>`
      : '';
    const ftrHtml = (hf.footerText && !suppressFirstHf)
      ? `<div class="sheet-custom-footer no-edit" aria-hidden="true" style="text-align:${escapeHtmlText(hf.footerAlign || 'left')};">${escapeHtmlText(hf.footerText)}</div>`
      : '';

    const sheetStyle = `
      --margin-top: ${Number(margins.top ?? 2.0)}cm;
      --margin-bottom: ${Number(margins.bottom ?? 2.0)}cm;
      --margin-left: ${Number(margins.left ?? 2.5)}cm;
      --margin-right: ${Number(margins.right ?? 2.0)}cm;
      --printable-h-mm: ${dims.printableHeightMm}mm;
      --doc-font: '${escapeHtmlText(fontFamily)}', serif;
      --doc-font-size: ${escapeHtmlText(String(fontSize))}pt;
      --doc-line-height: ${escapeHtmlText(String(lineSpacing))};
      --doc-para-after: ${escapeHtmlText(String(paragraphSpacing))}pt;
    `.trim();

    const pageShowKop = showKop && (
      page?.showKop !== undefined
        ? Boolean(page.showKop)
        : (idx === 0 || Boolean(item.isCombinedMailMerge || item.showKopEachPage))
    );
    const pageKopUrl = sanitizeSafeUrl(page?.kopImage || kopUrl, 'src') || DEFAULT_KOP_DATA_URL;
    const safePageHtml = sanitizeDocumentHtml(page.html || '<p><br></p>') || '<p><br></p>';

    const innerSheet = `
      <div class="smart-paper-sheet paper-${escapeHtmlText(paperSize)} ${orientation === 'landscape' ? 'landscape' : ''}" style="${sheetStyle}">
        ${wmHtml}
        ${pageShowKop ? `<div class="sheet-kop-container"><img src="${escapeHtmlText(pageKopUrl)}" alt="Kop Surat" class="sheet-kop-image" /></div>` : ''}
        <div class="smart-editable-page outgoing-readonly-page">${safePageHtml}</div>
        ${hdrHtml}
        ${ftrHtml}
        <div class="floating-qr-stage" data-qr-page="${idx}">${qrHtml}</div>
      </div>
    `;

    if (isForPrint || firstPageOnly) {
      return `<div class="smart-page-wrapper">${innerSheet}</div>`;
    }

    return `
      <div class="smart-page-wrapper outgoing-sheet-wrapper" style="--sheet-w-mm: ${dims.sheetWidthMm}; --sheet-h-mm: ${dims.sheetHeightMm};">
        ${pages.length > 1 ? `<div class="smart-page-header-bar"><span class="smart-page-pill">Halaman ${idx + 1} dari ${pages.length}</span></div>` : ''}
        <div class="outgoing-sheet-zoom-slot">
          ${innerSheet}
        </div>
      </div>
    `;
  }).join('');

  return `
    <div class="smart-pages-stack ${isForPrint ? 'outgoing-print-stack' : 'outgoing-preview-stack'}" data-total-pages="${totalPageCount}" data-paper-size="${escapeHtmlText(paperSize)}" data-orientation="${escapeHtmlText(orientation)}" style="--prev-scale: 1;">
      ${pagesHtml}
    </div>
  `;
}

/**
 * Kalibrasi Barcode QR khusus pada thumbnail kartu halaman 1 tanpa salah menaruh QR halaman lanjut ke halaman 1.
 */
export function calibrateMiniCardQrStage(stageEl, item) {
  if (!stageEl || !item) return;
  const isSah = (item.verificationStatus === 'sah' || item.isVerifiedSah) && item.verificationStatus !== 'revoked';
  if (!isSah || !item.qrDataUrl) return;
  const rawPlacement = item.qrPlacement || item.documentSnapshot?.qrPlacement || null;
  if (rawPlacement?.customPositioned) return;

  const stack = stageEl.querySelector('.outgoing-preview-stack');
  const totalPages = Math.max(1, Number(stack?.dataset?.totalPages) || 1);
  const qrStage = stageEl.querySelector('.floating-qr-stage[data-qr-page="0"]');
  if (!qrStage) return;

  const school = store.getEffectiveSchoolForDocument(item.documentSnapshot || item) || store.getState().schoolProfile || {};
  const basePlacement = rawPlacement
    ? normalizeQrPlacement(rawPlacement, totalPages)
    : findPreferredSignatureQrPlacement(item.documentSnapshot, totalPages, school);
  if (basePlacement.pageIndex !== 0) {
    qrStage.innerHTML = '';
    return;
  }

  const targetSizePx = Math.max(76, Number(basePlacement.sizePx) || 94);
  const calibrated = calibratePlacementFromDom([qrStage], { ...basePlacement, sizePx: targetSizePx }, targetSizePx, {
    docModel: item.documentSnapshot || null,
    school,
    preserveExplicitSize: Boolean(rawPlacement?.sizePx)
  });
  qrStage.innerHTML = buildFloatingQrElementHtml({
    qrDataUrl: item.qrDataUrl,
    placement: calibrated,
    signerRole: item.signerRole || 'kepala_sekolah',
    principalName: school.principalName || '',
    signerName: item.signerName || '',
    school,
    interactive: false,
    pageCount: totalPages
  });
}

/**
 * Susun payload spesifikasi miniature dokumen halaman-1 untuk Card View (dipakai Surat Keluar & Gudang Surat).
 */
export function buildDocumentMiniThumbSpec(item, { signatureMode = 'auto', needsHydrate = false, badgeText = '' } = {}) {
  if (!item) {
    return {
      renderedHtml: '',
      paperSize: 'a4',
      orientation: 'portrait',
      totalPages: 1,
      needsHydrate: false,
      badgeText: ''
    };
  }
  const renderedHtml = renderReadOnlyDocumentHtml(item, {
    signatureMode,
    isForPrint: false,
    firstPageOnly: true
  });
  const doc = item.documentSnapshot || item.document || null;
  const snapOpts = item.smartPagesSnapshot?.letterOptions || {};
  const defaultOpts = store.getLetterOptions();
  const paperSize = String(doc?.paperSize || doc?.pageSetup?.paperSize || snapOpts.paperSize || defaultOpts.paperSize || 'a4').toLowerCase();
  const orientation = String(doc?.orientation || doc?.pageSetup?.orientation || snapOpts.orientation || defaultOpts.orientation || 'portrait').toLowerCase();
  const pageMatch = /data-total-pages="(\d+)"/.exec(renderedHtml);
  const totalPages = Math.max(1, Number(pageMatch?.[1]) || 1);
  return {
    renderedHtml,
    paperSize,
    orientation,
    totalPages,
    needsHydrate,
    badgeText
  };
}

function buildOutgoingMiniThumbSpec(item) {
  const needsHydrate = Boolean(
    getStoredAuthToken() && (
      (item.hasExternalSnapshot && !item.smartPagesSnapshot?.pages?.length) ||
      (item.hasArchivedPdf && !item.archivedPdfBase64)
    )
  );
  const badgeText = item.isCombinedMailMerge
    ? `${item.mergeCount || item.snapshotPageCount || ''} Surat`
    : ((item.hasArchivedPdf || item.archiveFormat === 'pdf') ? 'PDF 1:1' : '');
  return buildDocumentMiniThumbSpec(item, {
    signatureMode: 'auto',
    needsHydrate,
    badgeText
  });
}
