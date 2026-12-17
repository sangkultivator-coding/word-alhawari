/**
 * js/ui/generalDocsView.js - Antarmuka Gudang Dokumen Massal (Non-Persuratan)
 * Enterprise Document Vault dengan scroll penuh, 2 mode tampilan (List & Card),
 * pengelompokan folder & kategori, pencarian typo-tolerant, pratinjau langsung, serta aksi massal.
 */

import { store } from '../state.js';
import { showToast } from './notification.js';
import { canDeleteIncomingItem } from '../auth/permissions.js';
import { uiIcon } from './icons.js';
import { parseSpreadsheetInput } from '../letters/mailMerge.js';
import { downloadFile } from '../utils/download.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';
import {
  GENERAL_DOC_CATEGORIES,
  GENERAL_DOC_TYPE_GROUPS,
  GENERAL_DOC_AUTO_COMPRESS_THRESHOLD_BYTES,
  DEFAULT_STORAGE_CAPACITY_GB,
  BYTES_PER_GB,
  STORAGE_CAPACITY_PRESETS_GB,
  autoRenameGeneralDocFile,
  base64ToUint8Array,
  buildAutoGroupedDriveFolderName,
  buildGeneralDocFolderSummaries,
  computeGeneralDocsStats,
  computeStorageCapacityMetrics,
  deriveGeneralDocTitle,
  detectGeneralDocFileKind,
  detectGeneralDocTypeGroup,
  filterAndSortGeneralDocs,
  formatGeneralDocSize,
  formatStorageCapacitySize,
  suggestCategoryAndFolderForFiles,
  scanGeneralDocsAnomalies,
  getGeneralDocMimeFromName,
  getGeneralDocTypeMeta,
  isCompressibleGeneralDoc,
  isZipFileName,
  normalizeGeneralDocTags,
  readGeneralDocFileToBase64,
  sanitizeDriveCompatibleFolderName
} from '../letters/generalDocs.js';
import {
  COMPRESSION_PRESETS,
  compressGeneralDocFile
} from '../letters/fileCompressor.js';
import {
  deleteGeneralDocCloud,
  fetchDriveStorageQuotaCloud,
  fetchGeneralDocFileCloud,
  fetchWorkspaceBootstrap,
  getStoredAuthToken,
  recordGeneralDocCloud,
  saveGeneralDocFoldersCloud,
  syncGeneralDocDriveCloud,
  updateGeneralDocCloud
} from '../sync/workspaceClient.js';

const VIEW_MODE_LS_KEY = 'doc_vault_view_mode_v1';
const STORAGE_QUOTA_GB_LS_KEY = 'doc_vault_storage_quota_gb_v1';
const localImageThumbMap = new Map();
const thumbBackfilledSet = new Set();
let lastAutoQuotaFetchAt = 0;
let driveQuotaNeedGasUpdate = false;
let driveQuotaLastError = '';

function getConfiguredStorageCapacityGb(schoolProfile = null) {
  const fromProfile = Number(schoolProfile?.storageCapacityGb);
  if (Number.isFinite(fromProfile) && fromProfile > 0) {
    return fromProfile;
  }
  try {
    if (typeof localStorage !== 'undefined') {
      const saved = Number(localStorage.getItem(STORAGE_QUOTA_GB_LS_KEY));
      if (Number.isFinite(saved) && saved > 0) return saved;
    }
  } catch {}
  return DEFAULT_STORAGE_CAPACITY_GB;
}

function saveConfiguredStorageCapacityGb(gb) {
  const raw = Number(gb);
  const cleanGb = Number.isFinite(raw) && raw > 0 ? Math.min(100000, Math.round(raw * 100) / 100) : DEFAULT_STORAGE_CAPACITY_GB;
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(STORAGE_QUOTA_GB_LS_KEY, String(cleanGb));
    }
  } catch {}
  if (typeof store?.updateSchoolProfile === 'function') {
    try {
      store.updateSchoolProfile({ storageCapacityGb: cleanGb });
    } catch {}
  }
  return cleanGb;
}

function rememberLocalImageThumb(docId, dataUrl) {
  if (!docId || !dataUrl) return;
  localImageThumbMap.set(docId, dataUrl);
  if (localImageThumbMap.size > 120) {
    const oldest = localImageThumbMap.keys().next().value;
    localImageThumbMap.delete(oldest);
  }
}

async function createImageThumbDataUrlFromBlob(blob, { maxWidth = 380, quality = 0.72 } = {}) {
  if (!blob || typeof document === 'undefined' || typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
    return '';
  }
  const objUrl = URL.createObjectURL(blob);
  try {
    const img = await new Promise((resolve, reject) => {
      const im = new Image();
      im.onload = () => resolve(im);
      im.onerror = () => reject(new Error('Gagal memuat gambar thumbnail.'));
      im.src = objUrl;
    });
    const natW = Math.max(1, img.naturalWidth || img.width || 1);
    const natH = Math.max(1, img.naturalHeight || img.height || 1);
    const ratio = Math.min(1, maxWidth / Math.max(natW, natH));
    const w = Math.max(1, Math.round(natW * ratio));
    const h = Math.max(1, Math.round(natH * ratio));
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);
    const dataUrl = canvas.toDataURL('image/jpeg', quality);
    canvas.width = 0;
    return dataUrl && dataUrl.length <= 92_000 ? dataUrl : '';
  } catch {
    return '';
  } finally {
    try { URL.revokeObjectURL(objUrl); } catch {}
  }
}

async function createImageThumbDataUrlFromBase64(fileBase64, mimeType = 'image/jpeg', opts = {}) {
  if (!fileBase64 || typeof Blob === 'undefined') return '';
  try {
    const bytes = base64ToUint8Array(fileBase64);
    const blob = new Blob([bytes], { type: mimeType || 'image/jpeg' });
    return await createImageThumbDataUrlFromBlob(blob, opts);
  } catch {
    return '';
  }
}

let docSearchQuery = '';
let docTypeGroupFilter = 'all';
let docKindFilter = 'all';
let docCategoryFilter = 'all';
let docFolderFilter = 'all';
let docYearFilter = 'all';
let docSortBy = 'newest';
let docFoldersCollapsed = false;
let docViewMode = loadPersistedViewMode();
const selectedDocIds = new Set();

function loadPersistedViewMode() {
  try {
    if (typeof localStorage !== 'undefined') {
      const saved = localStorage.getItem(VIEW_MODE_LS_KEY);
      if (saved === 'card' || saved === 'list') return saved;
    }
  } catch {}
  if (typeof window !== 'undefined' && window.innerWidth <= 768) {
    return 'card';
  }
  return 'list';
}

function persistViewMode(mode) {
  docViewMode = mode === 'card' ? 'card' : 'list';
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(VIEW_MODE_LS_KEY, docViewMode);
    }
  } catch {}
}

function escapeHtml(str = '') {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatReadableDate(val = '') {
  const s = String(val || '').trim();
  if (!s) return '-';
  const d = new Date(s.length === 10 ? `${s}T00:00:00` : s);
  if (!Number.isNaN(d.getTime())) {
    return d.toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' });
  }
  return s;
}

function collectAvailableYears(list = []) {
  const set = new Set([String(new Date().getFullYear())]);
  for (const item of Array.isArray(list) ? list : []) {
    if (item?.year) set.add(String(item.year));
  }
  return [...set].sort((a, b) => Number(b) - Number(a));
}

function googleDriveSvg(size = 16) {
  return `
    <svg width="${size}" height="${size}" viewBox="0 0 87.3 78" aria-hidden="true">
      <path d="m6.6 66.85 3.85 6.65c.8 1.4 1.95 2.5 3.3 3.3l13.75-23.8h-27.5c0 1.55.4 3.1 1.2 4.5z" fill="#0066da"/>
      <path d="m43.65 25-13.75-23.8c-1.35.8-2.5 1.9-3.3 3.3l-25.4 44a9.06 9.06 0 0 0-1.2 4.5h27.5z" fill="#00ac47"/>
      <path d="m73.55 76.8c1.35-.8 2.5-1.9 3.3-3.3l1.6-2.75 7.65-13.25c.8-1.4 1.2-2.95 1.2-4.5h-27.502l5.852 11.5z" fill="#ea4335"/>
      <path d="m43.65 25 13.75-23.8c-1.35-.8-2.9-1.2-4.5-1.2h-18.5c-1.6 0-3.15.45-4.5 1.2z" fill="#00832d"/>
      <path d="m59.8 53h-32.3l-13.75 23.8c1.35.8 2.9 1.2 4.5 1.2h50.8c1.6 0 3.15-.45 4.5-1.2z" fill="#2684fc"/>
      <path d="m73.4 26.5-12.7-22c-.8-1.4-1.95-2.5-3.3-3.3l-13.75 23.8 16.15 28h27.45c0-1.55-.4-3.1-1.2-4.5z" fill="#ffba00"/>
    </svg>
  `;
}

function getFileSquareGlyph(fileKind = '', fileName = '') {
  const kind = ['pdf', 'word', 'excel', 'ppt', 'image', 'other', 'blocked'].includes(fileKind)
    ? fileKind
    : detectGeneralDocFileKind(fileName, '');
  if (kind === 'pdf') return { code: 'PDF', cls: 'is-pdf' };
  if (kind === 'word') return { code: 'W', cls: 'is-word' };
  if (kind === 'excel') return { code: 'X', cls: 'is-excel' };
  if (kind === 'ppt') return { code: 'P', cls: 'is-ppt' };
  if (kind === 'image') return { code: 'IMG', cls: 'is-image' };
  return { code: 'DOC', cls: 'is-other' };
}

async function extractPptxSlidesPreview(bytes) {
  const ZipCtor = typeof window !== 'undefined' ? window.JSZip : null;
  if (typeof ZipCtor !== 'function') return [];
  try {
    const zip = await ZipCtor.loadAsync(bytes);
    const slideEntries = Object.keys(zip.files || {})
      .map((path) => {
        const m = path.match(/^ppt\/slides\/slide(\d+)\.xml$/i);
        return m ? { path, num: Number(m[1]) } : null;
      })
      .filter(Boolean)
      .sort((a, b) => a.num - b.num);
    const slides = [];
    const docParser = typeof DOMParser === 'function' ? new DOMParser() : null;
    for (const s of slideEntries.slice(0, 60)) {
      const xmlText = await zip.files[s.path].async('string');
      let paragraphs = [];
      if (docParser) {
        const xmlDoc = docParser.parseFromString(xmlText, 'application/xml');
        const pNodes = [...xmlDoc.getElementsByTagName('a:p')];
        paragraphs = pNodes
          .map(p => [...p.getElementsByTagName('a:t')].map(t => t.textContent || '').join('').trim())
          .filter(Boolean);
      } else {
        paragraphs = [...xmlText.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/gi)].map(m => m[1]).filter(Boolean);
      }
      slides.push({ num: s.num, lines: paragraphs });
    }
    return slides;
  } catch {
    return [];
  }
}

async function resolveGeneralDocBinary(item) {
  if (!item?.id) return null;
  const cached = await store.getGeneralDocFileLocal(item.id);
  if (cached?.fileBase64) return cached;
  if (getStoredAuthToken()) {
    const res = await fetchGeneralDocFileCloud(item.id);
    if (res?.ok && res.fileBase64) {
      const fileRec = {
        id: item.id,
        fileName: res.fileName || item.fileName,
        mimeType: res.mimeType || item.mimeType || getGeneralDocMimeFromName(item.fileName),
        fileKind: res.fileKind || item.fileKind,
        fileBase64: res.fileBase64
      };
      store.saveGeneralDocFileLocal(item.id, fileRec);
      return fileRec;
    }
  }
  return null;
}

function triggerDownloadFromRec(fileRec, fallbackName = 'dokumen') {
  if (!fileRec?.fileBase64) return false;
  const bytes = base64ToUint8Array(fileRec.fileBase64);
  const mime = fileRec.mimeType || getGeneralDocMimeFromName(fileRec.fileName || fallbackName);
  const blob = new Blob([bytes], { type: mime });
  downloadFile(blob, fileRec.fileName || fallbackName);
  return true;
}

export function renderGeneralDocsView(container) {
  const prevScrollTop = container.querySelector('#gd-scroll-page')?.scrollTop || 0;
  const state = store.getState();
  const user = state.authUser;
  const canDelete = canDeleteIncomingItem(user, state.authPermissions);
  const allDocs = store.getGeneralDocuments();
  const incomingLetters = Array.isArray(state.incomingLetters) ? state.incomingLetters : [];
  const customFolders = typeof store.getGeneralDocFolders === 'function' ? store.getGeneralDocFolders() : [];
  const folderSummaries = buildGeneralDocFolderSummaries(allDocs, customFolders);
  const stats = computeGeneralDocsStats(allDocs);
  const configuredCapGb = getConfiguredStorageCapacityGb(state.schoolProfile);
  const liveDriveQuota = state.driveStatus?.storageQuota?.limitBytes > 0
    ? state.driveStatus.storageQuota
    : null;
  const capacity = computeStorageCapacityMetrics({
    generalDocs: allDocs,
    incomingLetters,
    totalCapacityBytes: configuredCapGb * BYTES_PER_GB,
    liveDriveQuota
  });
  const driveAccountEmail = String(
    capacity.driveAccountEmail || state.driveStatus?.accountEmail || 'tuancraf1@gmail.com'
  );
  const capacityStatusText = capacity.statusLevel === 'critical'
    ? 'Hampir Penuh (Kritis)'
    : (capacity.statusLevel === 'warning' ? 'Perlu Perhatian' : 'Kapasitas Aman');
  const freePctLabel = `${capacity.freePercent.toFixed(capacity.freePercent >= 99.9 || capacity.freePercent === 0 ? 0 : (capacity.freePercent > 90 ? 2 : 1))}%`;
  const years = collectAvailableYears(allDocs);
  const filtered = filterAndSortGeneralDocs(allDocs, {
    query: docSearchQuery,
    typeGroup: docTypeGroupFilter,
    fileKind: docKindFilter,
    kategori: docCategoryFilter,
    folder: docFolderFilter,
    year: docYearFilter,
    sortBy: docSortBy
  });

  const activeFolderMeta = (docFolderFilter !== 'all' && docFolderFilter !== '__none__')
    ? (folderSummaries.find(f => f.name.toLowerCase() === String(docFolderFilter).toLowerCase()) || {
        name: docFolderFilter,
        driveSlug: String(docFolderFilter).replace(/\s+/g, '_'),
        group: 'documents',
        kategori: 'Umum / Lainnya',
        count: filtered.length,
        driveFolderUrl: filtered.find(d => d?.driveFolderUrl)?.driveFolderUrl || ''
      })
    : null;
  const unfolderedCount = allDocs.filter(d => !String(d?.folder || '').trim()).length;

  const existingSet = new Set(allDocs.map(d => d.id));
  for (const sid of [...selectedDocIds]) {
    if (!existingSet.has(sid)) selectedDocIds.delete(sid);
  }

  const driveConfigured = Boolean(state.driveStatus?.configured);
  const driveRootUrl = String(state.driveStatus?.rootFolderUrl || '').trim();
  const allFilteredSelected = filtered.length > 0 && filtered.every(d => selectedDocIds.has(d.id));
  const pendingDriveTotal = Math.max(0, stats.total - stats.driveSyncedCount);

  container.innerHTML = `
    <div class="view-atmosphere doc-vault-scroll-page" id="gd-scroll-page">
      <div id="gd-page-drop-overlay" class="doc-vault-page-drop-overlay hidden" aria-hidden="true">
        <div class="doc-vault-page-drop-box">
          <div class="doc-vault-drop-icon">${uiIcon('cloudUpload', 28)}</div>
          <strong>Lepaskan Berkas di Sini untuk Unggah Massal</strong>
          <span>PDF, Word, Excel, PPT/PPTX, gambar, audio/video, arsip ZIP, &amp; dokumen aman lain (tanpa batas ukuran)</span>
        </div>
      </div>

      <div class="doc-vault-shell">
        <!-- BREADCRUMB -->
        <nav class="doc-vault-breadcrumb" aria-label="Breadcrumb">
          <span>Beranda</span>
          <span class="doc-vault-crumb-sep">&rsaquo;</span>
          <strong>Gudang File &amp; Dokumen</strong>
          ${activeFolderMeta ? `<span class="doc-vault-crumb-sep">&rsaquo;</span><strong>${escapeHtml(activeFolderMeta.name)}</strong>` : ''}
        </nav>

        <!-- BANNER HERO RINGKAS KHUSUS MOBILE (SUPER-APP) -->
        <div class="doc-vault-mobile-hero" aria-label="Ringkasan AI DocBuilder">
          <div class="doc-vault-mobile-hero-copy">
            <strong>Kelola Dokumen Sekolah Lebih Cepat &amp; Cerdas</strong>
            <span>Buat, simpan, kelola, dan distribusikan dokumen dengan AI.</span>
          </div>
          <div class="doc-vault-mobile-hero-art" aria-hidden="true">
            <span class="hero-art-badge">W</span>
            ${uiIcon('cloudUpload', 22)}
          </div>
        </div>

        <!-- HEADER ENTERPRISE -->
        <header class="doc-vault-header">
          <div class="doc-vault-header-lead">
            <div class="doc-vault-header-icon">${uiIcon('folder', 22)}</div>
            <div style="min-width:0;">
              <div class="doc-vault-title-row">
                <h2 class="doc-vault-title">Gudang File &amp; Dokumen</h2>
                <span class="doc-vault-scope-pill">Drive 05_Gudang_Dokumen</span>
              </div>
              <p class="doc-vault-subtitle">
                Penyimpanan dokumen, gambar, audio/video, &amp; file lainnya terkelompok per jenis &amp; folder Google Drive.
              </p>
            </div>
          </div>

          <div class="doc-vault-header-actions">
            <button type="button" id="btn-gd-refresh" class="btn btn-sm doc-vault-btn-outline">
              ${uiIcon('refresh', 14)}<span>Segarkan</span>
            </button>
            <button type="button" id="btn-gd-drive-portal" class="btn btn-sm doc-vault-btn-outline" title="${driveConfigured ? 'Buka folder Google Drive sekolah' : 'Status sinkron Google Drive'}">
              ${googleDriveSvg(15)}<span>Drive Sekolah</span>
            </button>
            <button type="button" id="btn-gd-new-folder" class="btn btn-sm doc-vault-btn-outline">
              ${uiIcon('vault', 14)}<span>+ Folder Baru</span>
            </button>
            <button type="button" id="btn-gd-scan-organize" class="btn btn-sm doc-vault-btn-outline" title="Pindai seluruh berkas untuk mendeteksi isi folder tidak sesuai, salah kategori, atau nama belum rapi">
              ${uiIcon('fileSearch', 14)}<span>Scan &amp; Rapikan</span>
            </button>
            <button type="button" id="btn-gd-camera-capture" class="btn btn-sm doc-vault-btn-outline doc-vault-btn-camera">
              ${uiIcon('camera', 14)}<span>Foto Langsung</span>
            </button>
            <button type="button" id="btn-gd-open-upload" class="btn btn-sm doc-vault-btn-navy">
              ${uiIcon('cloudUpload', 14)}<span>Unggah Massal Berkas</span>
            </button>
          </div>
        </header>

        <!-- BAR AKSI CEPAT INLINE MOBILE (STICKY TEPAT DI BAWAH HEADER, ANTI TUMPUK) -->
        <div class="doc-vault-mobile-dock" role="toolbar" aria-label="Aksi cepat mobile Gudang File">
          <button type="button" id="btn-gd-mobile-camera" class="doc-vault-mobile-dock-btn is-camera">
            ${uiIcon('camera', 16)}<span>Foto Kamera</span>
          </button>
          <button type="button" id="btn-gd-mobile-upload" class="doc-vault-mobile-dock-btn is-upload">
            ${uiIcon('cloudUpload', 16)}<span>Unggah</span>
          </button>
          <button type="button" id="btn-gd-mobile-scan" class="doc-vault-mobile-dock-btn">
            ${uiIcon('fileSearch', 16)}<span>Scan Rapikan</span>
          </button>
          <button type="button" id="btn-gd-mobile-folder" class="doc-vault-mobile-dock-btn">
            ${uiIcon('vault', 16)}<span>+ Folder</span>
          </button>
        </div>

        <!-- KPI STRIP 5 KOLOM -->
        <section class="doc-vault-kpi-grid" aria-label="Ringkasan Gudang Dokumen">
          <div class="doc-vault-kpi-card">
            <div class="doc-vault-kpi-icon is-slate">${uiIcon('docClean', 18)}</div>
            <div class="doc-vault-kpi-body">
              <div class="doc-vault-kpi-label">Total Dokumen</div>
              <div class="doc-vault-kpi-val">${stats.total}</div>
              <div class="doc-vault-kpi-sub is-positive">&uarr; Arsip aktif tersimpan</div>
            </div>
          </div>

          <div class="doc-vault-kpi-card is-mint-highlight">
            <div class="doc-vault-kpi-icon is-mint">${uiIcon('folder', 18)}</div>
            <div class="doc-vault-kpi-body">
              <div class="doc-vault-kpi-label">Folder Aktif</div>
              <div class="doc-vault-kpi-val">${folderSummaries.length}</div>
              <div class="doc-vault-kpi-sub">Subfolder Drive otomatis</div>
            </div>
          </div>

          <div class="doc-vault-kpi-card">
            <div class="doc-vault-kpi-icon is-slate">${uiIcon('layers', 18)}</div>
            <div class="doc-vault-kpi-body">
              <div class="doc-vault-kpi-label">Komposisi Format</div>
              <div class="doc-vault-kpi-chips">
                <span class="doc-vault-mini-chip is-pdf">PDF ${stats.pdfCount}</span>
                <span class="doc-vault-mini-chip is-word">Word ${stats.wordCount}</span>
                <span class="doc-vault-mini-chip is-excel">Excel ${stats.excelCount}</span>
                ${stats.pptCount > 0 ? `<span class="doc-vault-mini-chip is-ppt">PPT ${stats.pptCount}</span>` : ''}
                ${(stats.imageCount + stats.otherCount) > 0 ? `<span class="doc-vault-mini-chip is-other">Lain ${stats.imageCount + stats.otherCount}</span>` : ''}
              </div>
            </div>
          </div>

          <div class="doc-vault-kpi-card">
            <div class="doc-vault-kpi-icon is-slate">${uiIcon('archive', 18)}</div>
            <div class="doc-vault-kpi-body">
              <div class="doc-vault-kpi-label">Total Ukuran Arsip</div>
              <div class="doc-vault-kpi-val">${formatGeneralDocSize(stats.totalBytes)}</div>
              <div class="doc-vault-kpi-sub">${capacity.usedPercentLabel} dari ${formatStorageCapacitySize(capacity.totalCapacityBytes)}</div>
            </div>
          </div>

          <div class="doc-vault-kpi-card">
            <div class="doc-vault-kpi-icon is-drive">${googleDriveSvg(20)}</div>
            <div class="doc-vault-kpi-body">
              <div class="doc-vault-kpi-label">Sinkron Drive</div>
              <div class="doc-vault-kpi-val" style="display:flex;align-items:center;gap:6px;">
                <span>${stats.driveSyncedCount} / ${stats.total}</span>
                ${stats.total > 0 && pendingDriveTotal === 0 ? `<span class="doc-vault-check-dot">${uiIcon('check', 11)}</span>` : ''}
              </div>
              <div class="doc-vault-kpi-sub">${pendingDriveTotal > 0 ? `${pendingDriveTotal} menunggu Drive` : 'Semua arsip tersinkron'}</div>
            </div>
          </div>
        </section>

        <!-- PANEL KAPASITAS PENYIMPANAN (DIGUNAKAN / RUANG KOSONG / TOTAL KAPASITAS) -->
        <section class="doc-vault-storage-card" id="gd-storage-capacity-card" aria-label="Kapasitas Penyimpanan Cloud dan Drive">
          <div class="doc-vault-storage-head">
            <div class="doc-vault-storage-title-wrap">
              <span class="doc-vault-storage-ico">${googleDriveSvg(17)}</span>
              <div>
                <div class="doc-vault-storage-title-row">
                  <strong>Kapasitas Penyimpanan</strong>
                  <span class="doc-vault-storage-status is-${capacity.statusLevel}">${capacityStatusText}</span>
                  ${capacity.isLiveDriveQuota
                    ? `<span class="doc-vault-storage-source is-live" title="Dibaca langsung dari akun Google Drive tertaut">&#9679; Live Google Drive</span>`
                    : `<span class="doc-vault-storage-source is-manual" title="Menggunakan patokan manual sampai Code.gs membaca kuota live Drive">Estimasi Manual</span>`}
                </div>
                <div class="doc-vault-storage-sub">
                  Terpakai <strong>${formatStorageCapacitySize(capacity.usedBytes)}</strong> (${capacity.usedPercentLabel}) dari total kapasitas <strong>${formatStorageCapacitySize(capacity.totalCapacityBytes)}</strong>
                  ${driveAccountEmail ? ` &bull; Akun <code>${escapeHtml(driveAccountEmail)}</code>` : ''}
                </div>
              </div>
            </div>
            <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
              <button type="button" id="btn-gd-sync-quota" class="btn btn-sm doc-vault-btn-outline" title="Ambil kuota kapasitas asli langsung dari akun Google Drive tertaut">
                ${uiIcon('refresh', 13)}<span>Cek Kuota Live</span>
              </button>
              <button type="button" id="btn-gd-config-capacity" class="btn btn-sm doc-vault-btn-outline" title="Atur kuota kapasitas cadangan bila akun belum terbaca live">
                ${uiIcon('sliders', 13)}<span>Atur Kapasitas</span>
              </button>
            </div>
          </div>

          ${!capacity.isLiveDriveQuota && driveQuotaNeedGasUpdate ? `
            <div class="doc-vault-storage-notice">
              ${uiIcon('alertCircle', 14)}
              <span>Agar kapasitas asli akun Google Drive (mis. 400 GB / 5 TB) terbaca otomatis tanpa isi manual, salin pembaruan <code>code.gs</code> ke <strong>script.google.com</strong> lalu klik <strong>Deploy &rarr; Versi Baru</strong>, kemudian tekan <strong>Cek Kuota Live</strong>.</span>
            </div>
          ` : (!capacity.isLiveDriveQuota && driveQuotaLastError ? `
            <div class="doc-vault-storage-notice">
              ${uiIcon('alertCircle', 14)}
              <span>Belum bisa menarik kuota live Drive (${escapeHtml(driveQuotaLastError)}). Menampilkan kuota manual (${configuredCapGb} GB).</span>
            </div>
          ` : '')}

          <div class="doc-vault-storage-metrics">
            <div class="doc-vault-storage-metric is-used">
              <div class="doc-vault-storage-metric-label">Ruang Digunakan</div>
              <div class="doc-vault-storage-metric-val">${formatStorageCapacitySize(capacity.usedBytes)}</div>
              <div class="doc-vault-storage-metric-sub">
                ${capacity.usedPercentLabel} terpakai &bull;
                ${capacity.otherDriveUsedBytes > 0
                  ? `Aplikasi ${formatStorageCapacitySize(capacity.appUsedBytes)} + Drive Lain ${formatStorageCapacitySize(capacity.otherDriveUsedBytes)}`
                  : (capacity.incomingUsedBytes > 0
                    ? `Gudang ${formatStorageCapacitySize(capacity.vaultUsedBytes)} + Surat Masuk ${formatStorageCapacitySize(capacity.incomingUsedBytes)}`
                    : `${stats.total} berkas arsip`)}
              </div>
            </div>
            <div class="doc-vault-storage-metric is-free">
              <div class="doc-vault-storage-metric-label">Ruang Kosong</div>
              <div class="doc-vault-storage-metric-val">${formatStorageCapacitySize(capacity.freeBytes)}</div>
              <div class="doc-vault-storage-metric-sub">${freePctLabel} masih tersedia</div>
            </div>
            <div class="doc-vault-storage-metric is-total">
              <div class="doc-vault-storage-metric-label">Total Kapasitas</div>
              <div class="doc-vault-storage-metric-val">${formatStorageCapacitySize(capacity.totalCapacityBytes)}</div>
              <div class="doc-vault-storage-metric-sub">
                ${capacity.isLiveDriveQuota
                  ? `Live Google Drive (${escapeHtml(driveAccountEmail)})`
                  : `Kuota Manual (${configuredCapGb >= 1024 ? `${configuredCapGb / 1024} TB` : `${configuredCapGb} GB`})`}
              </div>
            </div>
          </div>

          <div class="doc-vault-storage-track" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="${Math.round(capacity.usedPercent)}" aria-label="Penggunaan ruang penyimpanan">
            ${capacity.segments.map((seg) => {
              if (seg.bytes <= 0) return '';
              const minStyle = seg.pct < 0.8 ? 'min-width: 5px;' : '';
              return `<span class="doc-vault-storage-seg ${seg.colorClass}" style="width:${seg.pct.toFixed(4)}%;${minStyle}" title="${escapeHtml(seg.label)}: ${formatStorageCapacitySize(seg.bytes)}"></span>`;
            }).join('')}
          </div>

          <div class="doc-vault-storage-legend">
            ${capacity.segments.filter(s => (s.id !== 'incoming' && s.id !== 'otherDrive') || s.bytes > 0).map(seg => `
              <span class="doc-vault-storage-leg-item">
                <i class="doc-vault-storage-dot ${seg.colorClass}"></i>
                <span>${escapeHtml(seg.label)}:</span>
                <strong>${formatStorageCapacitySize(seg.bytes)}</strong>
              </span>
            `).join('')}
          </div>
        </section>

        <!-- BAR KELOMPOK JENIS UTAMA (DOKUMEN | GAMBAR | MEDIA | ARSIP) -->
        <div class="doc-vault-group-bar" role="tablist" aria-label="Kelompok jenis penyimpanan">
          ${[
            { id: 'all', label: `Semua Berkas (${stats.total})`, icon: uiIcon('layers', 14) },
            { id: 'documents', label: `Dokumen (${stats.groupCounts?.documents || 0})`, icon: uiIcon('docClean', 14) },
            { id: 'images', label: `Gambar & Foto (${stats.groupCounts?.images || 0})`, icon: uiIcon('image', 14) },
            { id: 'media', label: `Audio & Video (${stats.groupCounts?.media || 0})`, icon: uiIcon('video', 14) },
            { id: 'archives', label: `Arsip & File Lain (${stats.groupCounts?.archives || 0})`, icon: uiIcon('packageZip', 14) }
          ].map(g => `
            <button type="button" role="tab" aria-selected="${docTypeGroupFilter === g.id ? 'true' : 'false'}"
              class="doc-vault-group-pill ${docTypeGroupFilter === g.id ? 'is-active' : ''}" data-gd-group="${g.id}">
              ${g.icon}<span>${g.label}</span>
            </button>
          `).join('')}
        </div>

        ${activeFolderMeta ? `
          <!-- BANNER FOLDER AKTIF -->
          <div class="doc-vault-active-folder-bar">
            <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
              <button type="button" id="btn-gd-exit-folder" class="btn btn-sm doc-vault-btn-outline">
                ${uiIcon('chevronLeft', 14)}<span>Semua Folder</span>
              </button>
              <div>
                <div style="font-size:14px;font-weight:700;color:#0f172a;display:flex;align-items:center;gap:6px;">
                  ${uiIcon('folderOpen', 16)}<span>${escapeHtml(activeFolderMeta.name)}</span>
                </div>
                <div style="font-size:11.5px;color:#475569;">
                  Subfolder Drive: <code>05_Gudang_Dokumen/${escapeHtml(activeFolderMeta.driveSlug || activeFolderMeta.name)}</code> • ${activeFolderMeta.count} berkas
                </div>
              </div>
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap;">
              ${activeFolderMeta.driveFolderUrl ? `<a href="${escapeHtml(activeFolderMeta.driveFolderUrl)}" target="_blank" rel="noopener" class="btn btn-sm doc-vault-btn-outline">${googleDriveSvg(14)}<span>Buka Folder Drive</span></a>` : ''}
              <button type="button" id="btn-gd-upload-to-folder" class="btn btn-sm doc-vault-btn-navy">${uiIcon('cloudUpload', 13)}<span>Unggah ke Folder Ini</span></button>
            </div>
          </div>
        ` : docFolderFilter === '__none__' ? `
          <div class="doc-vault-active-folder-bar">
            <div style="display:flex;align-items:center;gap:10px;">
              <button type="button" id="btn-gd-exit-folder" class="btn btn-sm doc-vault-btn-outline">${uiIcon('chevronLeft', 14)}<span>Semua Folder</span></button>
              <strong style="font-size:13.5px;color:#0f172a;">Berkas Tanpa Folder (${unfolderedCount})</strong>
            </div>
          </div>
        ` : `
          <!-- SEKSI FOLDER PENYIMPANAN (FOLDER EXPLORER) -->
          <section class="doc-vault-folders-section" aria-label="Folder Penyimpanan">
            <div class="doc-vault-folders-head">
              <div class="doc-vault-folders-title">
                ${uiIcon('folderOpen', 16)}
                <span>Folder Penyimpanan (${folderSummaries.length})</span>
              </div>
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                ${unfolderedCount > 0 ? `<button type="button" id="btn-gd-show-unfoldered" class="btn btn-sm doc-vault-btn-outline">Tanpa Folder (${unfolderedCount})</button>` : ''}
                <button type="button" id="btn-gd-new-folder-inline" class="btn btn-sm doc-vault-btn-outline">${uiIcon('vault', 13)}<span>Buat Folder Baru</span></button>
                ${folderSummaries.length > 0 ? `<button type="button" id="btn-gd-toggle-folders" class="btn btn-sm doc-vault-btn-outline" aria-expanded="${docFoldersCollapsed ? 'false' : 'true'}">${uiIcon(docFoldersCollapsed ? 'chevronDown' : 'chevronUp', 13)}<span>${docFoldersCollapsed ? 'Tampilkan Folder' : 'Sembunyikan'}</span></button>` : ''}
              </div>
            </div>
            ${folderSummaries.length === 0 ? `
              <div style="font-size:12.5px;color:#64748b;padding:8px 4px;">Belum ada folder penyimpanan. Klik <strong>+ Folder Baru</strong> untuk mengelompokkan dokumen, gambar, atau video secara rapi ke Google Drive.</div>
            ` : docFoldersCollapsed ? '' : `
              <div class="doc-vault-folders-grid">
                ${folderSummaries.map(fld => `
                  <div class="doc-vault-folder-card" data-open-folder="${escapeHtml(fld.name)}">
                    <div class="doc-vault-folder-card-top">
                      <div style="display:flex;align-items:flex-start;gap:9px;min-width:0;flex:1;">
                        <div class="doc-vault-folder-badge is-${escapeHtml(fld.group || 'documents')}">
                          ${uiIcon(fld.group === 'images' ? 'image' : fld.group === 'media' ? 'video' : fld.group === 'archives' ? 'packageZip' : 'folder', 17)}
                        </div>
                        <div style="min-width:0;flex:1;">
                          <div class="doc-vault-folder-name" title="${escapeHtml(fld.name)}">${escapeHtml(fld.name)}</div>
                          <div class="doc-vault-folder-stats">${fld.count} berkas • ${formatGeneralDocSize(fld.totalBytes)}</div>
                        </div>
                      </div>
                      ${fld.driveFolderUrl ? `<a href="${escapeHtml(fld.driveFolderUrl)}" target="_blank" rel="noopener" class="doc-vault-status-pill is-synced gd-folder-link" title="Buka subfolder di Google Drive" style="text-decoration:none;flex-shrink:0;">${uiIcon('externalLink', 10)}<span>Drive</span></a>` : (fld.syncedCount > 0 ? `<span class="doc-vault-status-pill is-synced" style="flex-shrink:0;">Drive OK</span>` : '')}
                    </div>
                    <div class="doc-vault-folder-foot">
                      <div style="display:flex;gap:4px;flex-wrap:wrap;">
                        ${fld.byGroup?.documents ? `<span class="doc-vault-cat-chip">Dok ${fld.byGroup.documents}</span>` : ''}
                        ${fld.byGroup?.images ? `<span class="doc-vault-cat-chip">Img ${fld.byGroup.images}</span>` : ''}
                        ${fld.byGroup?.media ? `<span class="doc-vault-cat-chip">Media ${fld.byGroup.media}</span>` : ''}
                        ${fld.byGroup?.archives ? `<span class="doc-vault-cat-chip">Lain ${fld.byGroup.archives}</span>` : ''}
                      </div>
                      <div style="display:flex;gap:3px;" class="gd-folder-actions">
                        <button type="button" class="doc-vault-icon-act gd-folder-rename" data-folder-name="${escapeHtml(fld.name)}" title="Ganti Nama Folder">${uiIcon('edit', 12)}</button>
                        ${fld.count === 0 ? `<button type="button" class="doc-vault-icon-act is-danger gd-folder-delete" data-folder-name="${escapeHtml(fld.name)}" title="Hapus Folder Kosong">${uiIcon('trash', 12)}</button>` : ''}
                      </div>
                    </div>
                  </div>
                `).join('')}
              </div>
            `}
          </section>
        `}

        <!-- BAR TAB FORMAT + SWITCHER LIST / CARD -->
        <div class="doc-vault-tabs-bar">
          <div class="doc-vault-type-tabs" role="tablist" aria-label="Filter tipe berkas">
            ${[
              { id: 'all', label: `Semua (${stats.total})`, icon: uiIcon('docClean', 13), cls: 'is-all' },
              { id: 'pdf', label: `PDF (${stats.pdfCount})`, icon: `<span class="doc-vault-tab-dot is-pdf">P</span>`, cls: 'is-pdf' },
              { id: 'word', label: `Word (${stats.wordCount})`, icon: `<span class="doc-vault-tab-dot is-word">W</span>`, cls: 'is-word' },
              { id: 'excel', label: `Excel (${stats.excelCount})`, icon: `<span class="doc-vault-tab-dot is-excel">X</span>`, cls: 'is-excel' },
              { id: 'ppt', label: `PPT (${stats.pptCount})`, icon: `<span class="doc-vault-tab-dot is-ppt">PP</span>`, cls: 'is-ppt' },
              { id: 'image', label: `Gambar (${stats.imageCount})`, icon: uiIcon('image', 13), cls: 'is-image' },
              { id: 'other', label: `Lainnya (${stats.otherCount})`, icon: uiIcon('paperclip', 13), cls: 'is-other' }
            ].map(p => `
              <button type="button" role="tab" aria-selected="${docKindFilter === p.id ? 'true' : 'false'}"
                class="doc-vault-tab-btn ${docKindFilter === p.id ? 'is-active' : ''}" data-gd-kind="${p.id}">
                ${p.icon}<span>${p.label}</span>
              </button>
            `).join('')}
          </div>

          <div class="doc-vault-tabs-right">
            <div class="doc-vault-view-switch" role="group" aria-label="Mode tampilan data">
              <button type="button" class="doc-vault-view-btn ${docViewMode === 'list' ? 'is-active' : ''}" data-gd-view="list" title="Tampilan Daftar Tabel (List)">
                ${uiIcon('list', 14)}<span>List</span>
              </button>
              <button type="button" class="doc-vault-view-btn ${docViewMode === 'card' ? 'is-active' : ''}" data-gd-view="card" title="Tampilan Kartu Grid (Card)">
                ${uiIcon('grid', 14)}<span>Card</span>
              </button>
            </div>
          </div>
        </div>

        <!-- PANEL PENCARIAN, FILTER, & DATA -->
        <div class="doc-vault-workspace-card">
          <div class="doc-vault-filter-row">
            <div class="doc-vault-search-box">
              ${uiIcon('search', 15)}
              <input type="text" id="gd-search-input" class="form-control" value="${escapeHtml(docSearchQuery)}" placeholder="Cari judul, kode, nama berkas, folder, atau keterangan..." aria-label="Cari dokumen">
            </div>
            <select id="gd-filter-category" class="form-control doc-vault-select" aria-label="Filter kategori">
              <option value="all">Semua Kategori</option>
              ${GENERAL_DOC_CATEGORIES.map(c => `<option value="${escapeHtml(c)}" ${docCategoryFilter === c ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
            </select>
            <select id="gd-filter-folder" class="form-control doc-vault-select" aria-label="Filter folder">
              <option value="all">Semua Folder</option>
              <option value="__none__" ${docFolderFilter === '__none__' ? 'selected' : ''}>Tanpa Folder</option>
              ${folderSummaries.map(f => `<option value="${escapeHtml(f.name)}" ${docFolderFilter.toLowerCase() === f.name.toLowerCase() ? 'selected' : ''}>${escapeHtml(f.name)} (${f.count})</option>`).join('')}
            </select>
            <select id="gd-filter-year" class="form-control doc-vault-select-sm" aria-label="Filter tahun">
              <option value="all">Tahun</option>
              ${years.map(y => `<option value="${escapeHtml(y)}" ${docYearFilter === y ? 'selected' : ''}>${escapeHtml(y)}</option>`).join('')}
            </select>
            <select id="gd-sort-select" class="form-control doc-vault-select" aria-label="Urutkan">
              <option value="newest" ${docSortBy === 'newest' ? 'selected' : ''}>Terbaru Diunggah</option>
              <option value="oldest" ${docSortBy === 'oldest' ? 'selected' : ''}>Terlama</option>
              <option value="title_asc" ${docSortBy === 'title_asc' ? 'selected' : ''}>Judul A–Z</option>
              <option value="size_desc" ${docSortBy === 'size_desc' ? 'selected' : ''}>Ukuran Terbesar</option>
            </select>
            ${docViewMode === 'card' && filtered.length > 0 ? `
              <label class="doc-vault-card-selectall">
                <input type="checkbox" id="gd-check-all" ${allFilteredSelected ? 'checked' : ''}>
                <span>Pilih Semua (${filtered.length})</span>
              </label>
            ` : ''}
          </div>

          <!-- BAR AKSI MASSAL -->
          <div id="doc-vault-bulk-bar" class="doc-vault-bulk-bar ${selectedDocIds.size === 0 ? 'hidden' : ''}">
            <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
              <span id="gd-bulk-count" class="status-chip status-chip-blue" style="font-weight:700;">${selectedDocIds.size} dokumen dipilih</span>
              <span style="font-size:12px;color:#334155;">Aksi massal untuk seluruh berkas terpilih:</span>
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap;">
              <button type="button" id="btn-gd-bulk-zip" class="btn btn-sm doc-vault-btn-navy">${uiIcon('download', 13)}<span>Unduh ZIP Massal</span></button>
              <button type="button" id="btn-gd-bulk-move" class="btn btn-sm doc-vault-btn-outline">${uiIcon('folder', 13)}<span>Pindah Folder / Kategori</span></button>
              <button type="button" id="btn-gd-bulk-drive" class="btn btn-sm btn-success">${uiIcon('cloudUpload', 13)}<span>Kirim ke Drive</span></button>
              ${canDelete ? `<button type="button" id="btn-gd-bulk-delete" class="btn btn-sm btn-danger">${uiIcon('trash', 13)}<span>Hapus Terpilih</span></button>` : ''}
              <button type="button" id="btn-gd-bulk-clear" class="btn btn-sm doc-vault-btn-outline">Batal Pilih</button>
            </div>
          </div>

          <!-- AREA DATA (LIST ATAU CARD) -->
          ${filtered.length === 0 ? `
            <div class="doc-vault-empty-state">
              <div class="doc-vault-empty-icon">${uiIcon('folder', 34)}</div>
              <h3>${allDocs.length === 0 ? 'Gudang Dokumen Masih Kosong' : 'Tidak Ada Dokumen yang Cocok'}</h3>
              <p>
                ${allDocs.length === 0
                  ? 'Klik Unggah Massal Berkas atau seret banyak file (PDF, Word, Excel, PowerPoint, gambar, arsip) langsung ke halaman ini.'
                  : 'Coba ubah kata kunci pencarian, tab format, folder, atau kategori di atas.'}
              </p>
              ${allDocs.length === 0 ? `<button type="button" id="btn-gd-empty-upload" class="btn btn-sm doc-vault-btn-navy">${uiIcon('cloudUpload', 14)}<span>Mulai Unggah Massal</span></button>` : ''}
            </div>
          ` : docViewMode === 'card' ? `
            <div class="doc-vault-card-grid">
              ${filtered.map(doc => renderDocCardHtml(doc, { canDelete, selected: selectedDocIds.has(doc.id) })).join('')}
            </div>
          ` : `
            <div class="doc-vault-table-wrap">
              <table class="doc-vault-table">
                <thead>
                  <tr>
                    <th style="width:40px;text-align:center;">
                      <input type="checkbox" id="gd-check-all" ${allFilteredSelected ? 'checked' : ''} aria-label="Pilih semua dokumen tampil">
                    </th>
                    <th style="width:58px;">Tipe</th>
                    <th style="width:138px;">Kode Dokumen</th>
                    <th>Judul Dokumen &amp; Nama Berkas</th>
                    <th style="width:195px;">Folder / Kategori</th>
                    <th style="width:92px;">Ukuran</th>
                    <th style="width:130px;">Tanggal</th>
                    <th style="width:118px;">Status</th>
                    <th style="width:170px;text-align:right;">Tindakan</th>
                  </tr>
                </thead>
                <tbody>
                  ${filtered.map(doc => renderDocRowHtml(doc, { canDelete, selected: selectedDocIds.has(doc.id) })).join('')}
                </tbody>
              </table>
            </div>
          `}
        </div>
      </div>

      <input type="file" id="gd-quick-file-input" class="hidden" multiple>
      <input type="file" id="gd-camera-capture-input" accept="image/*" capture="environment" class="hidden">
    </div>

    <!-- MODAL UNGGAH MASSAL BERKAS -->
    <div id="modal-upload-general-docs" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 960px; width: 96vw; max-height: 92vh; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="display:flex;justify-content:space-between;align-items:flex-start;gap:12px;padding-bottom:10px;border-bottom:1px solid #e2e8f0;flex-shrink:0;">
          <div style="flex:1;min-width:0;">
            <h3 style="margin:0;font-size:16px;color:#0f172a;display:flex;align-items:center;gap:8px;">
              ${uiIcon('cloudUpload', 17)}<span>Unggah Massal Dokumen (Semua Format Aman)</span>
            </h3>
            <div style="font-size:12px;color:#64748b;margin-top:2px;">Pilih atau seret banyak berkas sekaligus lalu atur folder &amp; kategorinya dalam satu batch.</div>
          </div>
          <button type="button" id="btn-close-gd-upload" class="btn btn-sm btn-secondary" style="flex-shrink:0;">${uiIcon('x', 13)}<span>Tutup</span></button>
        </div>

        <div style="flex:1;min-height:0;overflow-y:auto;padding:12px 0;display:flex;flex-direction:column;gap:12px;">
          <div id="gd-modal-dropzone" class="doc-vault-modal-dropzone" role="button" tabindex="0">
            <input type="file" id="gd-modal-file-input" class="hidden" multiple>
            <div class="doc-vault-drop-icon-sm">${uiIcon('cloudUpload', 20)}</div>
            <div>
              <strong>Klik untuk Memilih Banyak Berkas — atau Seret File ke Sini</strong>
              <span>Mendukung PDF, Word, Excel, PPT/PPTX, gambar, audio/video, arsip ZIP, &amp; dokumen aman lain (tanpa batas ukuran).</span>
            </div>
          </div>

          <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:12px;">
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Kategori Batch</label>
              <select id="gd-up-category" class="form-control">
                ${GENERAL_DOC_CATEGORIES.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('')}
              </select>
            </div>
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Folder / Rak Penyimpanan</label>
              <input type="text" id="gd-up-folder" list="gd-folder-datalist" class="form-control" placeholder="Contoh: Akreditasi 2026">
              <datalist id="gd-folder-datalist">
                ${folderSummaries.map(f => `<option value="${escapeHtml(f.name)}">`).join('')}
              </datalist>
            </div>
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Tahun Arsip</label>
              <input type="text" id="gd-up-year" class="form-control" value="${new Date().getFullYear()}" maxlength="6">
            </div>
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Tag (pisahkan koma)</label>
              <input type="text" id="gd-up-tags" class="form-control" placeholder="mis. bos, semester 1">
            </div>
          </div>

          <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">
            <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
              <input type="file" id="gd-modal-folder-input" webkitdirectory directory multiple class="hidden">
              <button type="button" id="btn-gd-modal-camera" class="btn btn-sm doc-vault-btn-outline doc-vault-btn-camera">
                ${uiIcon('camera', 13)}<span>Ambil Foto Kamera</span>
              </button>
              <button type="button" id="btn-gd-add-more-files" class="btn btn-sm doc-vault-btn-outline">
                ${uiIcon('plus', 13)}<span>Tambah Berkas Lagi</span>
              </button>
              <button type="button" id="btn-gd-pick-local-folder" class="btn btn-sm doc-vault-btn-outline">
                ${uiIcon('folderOpen', 13)}<span>Pilih 1 Folder Lokal</span>
              </button>
              <button type="button" id="btn-gd-clear-queue" class="btn btn-sm doc-vault-btn-outline">Kosongkan Antrean</button>
            </div>
            <div id="gd-up-queue-summary" style="font-size:12px;color:#475569;font-weight:600;">0 berkas siap diunggah</div>
          </div>

          <label style="display:flex;align-items:center;gap:8px;font-size:12px;color:#1e293b;background:#eff6ff;border:1px solid #bfdbfe;border-radius:8px;padding:8px 10px;cursor:pointer;">
            <input type="checkbox" id="gd-up-auto-group-type">
            <span><strong>Kelompokkan Otomatis per Jenis di Google Drive</strong> (pisahkan subfolder Dokumen / Gambar / Media / Arsip secara otomatis)</span>
          </label>

          <div class="doc-vault-upload-tools-card">
            <div class="doc-vault-upload-tools-row">
              <label class="doc-vault-tool-check">
                <input type="checkbox" id="gd-up-auto-compress" checked>
                <span><strong>Kompres Ukuran Otomatis</strong> (PDF &amp; Gambar — bisa kompres manual / pakai asli per berkas)</span>
              </label>
              <div class="doc-vault-tool-preset-wrap">
                <label for="gd-up-compress-preset" style="font-size:11.5px;font-weight:600;color:#334155;">Target:</label>
                <select id="gd-up-compress-preset" class="form-control doc-vault-tool-select">
                  <option value="auto" selected>Otomatis (&lt; 10 MB • Tajam)</option>
                  <option value="balanced">Hemat (~3 MB)</option>
                  <option value="compact">Ekstra Kecil (~1,2 MB)</option>
                  <option value="none">Tanpa Kompresi (Asli)</option>
                </select>
                <button type="button" id="btn-gd-compress-all" class="btn btn-sm doc-vault-btn-outline" title="Kompres ulang seluruh PDF &amp; gambar secara manual">Kompres Semua</button>
                <button type="button" id="btn-gd-restore-all" class="btn btn-sm doc-vault-btn-outline" title="Kembalikan seluruh berkas ke file asli">Pakai Asli Semua</button>
              </div>
            </div>
            <div class="doc-vault-upload-tools-row">
              <label class="doc-vault-tool-check">
                <input type="checkbox" id="gd-up-auto-rename" checked>
                <span><strong>Auto-Rename Otomatis Sesuai Jenis File</strong> (PDF / WORD / EXCEL / PPT / FOTO / VIDEO — <em>kecuali .zip tetap nama asli</em>)</span>
              </label>
            </div>
            <div class="doc-vault-upload-tools-row">
              <label class="doc-vault-tool-check">
                <input type="checkbox" id="gd-up-auto-organize" checked>
                <span><strong>Otomatis Pilih Kategori &amp; Folder Sesuai Dokumen</strong> (pakai folder yang sudah ada jika cocok, atau buat folder baru otomatis)</span>
              </label>
              <span id="gd-up-auto-organize-note" style="font-size:11.5px;color:#15803d;font-weight:600;"></span>
            </div>
          </div>

          <div id="gd-up-progress-wrap" class="hidden" style="background:#eff6ff;border:1px solid #bfdbfe;border-radius:8px;padding:10px 12px;">
            <div style="display:flex;justify-content:space-between;font-size:12px;font-weight:600;color:#1d4ed8;margin-bottom:6px;">
              <span id="gd-up-progress-label">Mengunggah berkas...</span>
              <span id="gd-up-progress-pct">0%</span>
            </div>
            <div style="height:8px;background:#dbeafe;border-radius:99px;overflow:hidden;">
              <div id="gd-up-progress-bar" style="height:100%;width:0%;background:#1e3a5f;transition:width 0.2s;"></div>
            </div>
          </div>

          <div id="gd-up-queue-list" style="display:flex;flex-direction:column;gap:8px;"></div>
        </div>

        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;padding-top:10px;border-top:1px solid #e2e8f0;flex-shrink:0;">
          <span style="font-size:12px;color:#64748b;">File eksekusi berbahaya (.exe/.bat/.js/.ps1) diblokir • Tanpa batas ukuran berkas (chunked upload).</span>
          <div style="display:flex;gap:8px;">
            <button type="button" id="btn-gd-cancel-upload" class="btn btn-sm doc-vault-btn-outline">Batal</button>
            <button type="button" id="btn-gd-start-upload" class="btn btn-sm doc-vault-btn-navy">${uiIcon('cloudUpload', 13)}<span>Unggah Semua</span></button>
          </div>
        </div>
      </div>
    </div>

    <!-- MODAL PRATINJAU DOKUMEN -->
    <div id="modal-doc-vault-preview" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 1180px; width: 96vw; height: 94vh; max-height: 94vh; padding: 14px 18px; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; padding-bottom: 10px; border-bottom: 1px solid #e2e8f0; flex-shrink: 0;">
          <div style="flex: 1; min-width: 0;">
            <h3 id="modal-gd-prev-title" style="margin: 0; font-size: 16px; color: #0f172a; line-height: 1.35; overflow-wrap: anywhere; word-break: break-word;">Pratinjau Dokumen</h3>
            <div id="modal-gd-prev-sub" style="font-size: 12px; color: #64748b; margin-top: 3px; line-height: 1.4; overflow-wrap: anywhere; word-break: break-word;"></div>
          </div>
          <button type="button" id="btn-close-gd-prev" class="btn btn-sm btn-secondary" style="flex-shrink: 0;">${uiIcon('x', 13)}<span>Tutup</span></button>
        </div>
        <div id="modal-gd-prev-body" style="flex: 1; min-height: 0; min-width: 0; width: 100%; overflow: auto; padding: 12px; background: #e2e8f0; border-radius: 8px; margin: 10px 0; display: flex; flex-direction: column; align-items: center; justify-content: center; box-sizing: border-box;"></div>
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; padding-top: 8px; border-top: 1px solid #e2e8f0; flex-shrink: 0;">
          <div id="modal-gd-prev-status" style="font-size: 12px; color: #475569;"></div>
          <div style="display: flex; gap: 8px; flex-wrap: wrap;">
            <a id="btn-gd-prev-open-drive" href="#" target="_blank" rel="noopener" class="btn btn-sm btn-secondary hidden">${uiIcon('externalLink', 12)}<span>Buka di Google Drive</span></a>
            <button type="button" id="btn-gd-prev-download" class="btn btn-sm doc-vault-btn-navy">${uiIcon('download', 13)}<span>Unduh Berkas</span></button>
          </div>
        </div>
      </div>
    </div>

    <!-- MODAL EDIT METADATA DOKUMEN -->
    <div id="modal-edit-general-doc" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 520px; width: 94%;">
        <div class="modal-header" style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e2e8f0;">
          <h3 style="margin:0;font-size:16px;color:#0f172a;">Edit Info Dokumen</h3>
          <button type="button" id="btn-close-gd-edit" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <form id="form-gd-edit" style="display:flex;flex-direction:column;gap:10px;padding-top:12px;">
          <input type="hidden" id="gd-edit-id">
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Judul Dokumen</label>
            <input type="text" id="gd-edit-judul" class="form-control" required maxlength="200">
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Kategori</label>
              <select id="gd-edit-category" class="form-control">
                ${GENERAL_DOC_CATEGORIES.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('')}
              </select>
            </div>
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Folder</label>
              <input type="text" id="gd-edit-folder" list="gd-folder-datalist" class="form-control" placeholder="Opsional">
            </div>
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Tag (pisahkan koma)</label>
            <input type="text" id="gd-edit-tags" class="form-control">
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Catatan</label>
            <textarea id="gd-edit-catatan" class="form-control" rows="2" maxlength="400"></textarea>
          </div>
          <div style="display:flex;justify-content:flex-end;gap:8px;padding-top:6px;">
            <button type="button" id="btn-cancel-gd-edit" class="btn btn-sm btn-secondary">Batal</button>
            <button type="submit" class="btn btn-sm doc-vault-btn-navy">${uiIcon('save', 13)}<span>Simpan Perubahan</span></button>
          </div>
        </form>
      </div>
    </div>

    <!-- MODAL PINDAH FOLDER / KATEGORI MASSAL -->
    <div id="modal-move-general-docs" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 460px; width: 94%;">
        <div class="modal-header" style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e2e8f0;">
          <h3 style="margin:0;font-size:16px;color:#0f172a;">Pindah Folder / Kategori Massal</h3>
          <button type="button" id="btn-close-gd-move" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <form id="form-gd-move" style="display:flex;flex-direction:column;gap:10px;padding-top:12px;">
          <div id="gd-move-summary" style="font-size:12.5px;color:#475569;"></div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Kategori Baru</label>
            <select id="gd-move-category" class="form-control">
              <option value="__keep__">-- Pertahankan Kategori Masing-Masing --</option>
              ${GENERAL_DOC_CATEGORIES.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('')}
            </select>
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Nama Folder Tujuan (kosongkan untuk lepas folder)</label>
            <input type="text" id="gd-move-folder" list="gd-folder-datalist" class="form-control" placeholder="Contoh: Akreditasi 2026">
          </div>
          <div style="display:flex;justify-content:flex-end;gap:8px;padding-top:6px;">
            <button type="button" id="btn-cancel-gd-move" class="btn btn-sm btn-secondary">Batal</button>
            <button type="submit" class="btn btn-sm doc-vault-btn-navy">${uiIcon('folder', 13)}<span>Terapkan ke Terpilih</span></button>
          </div>
        </form>
      </div>
    </div>

    <!-- MODAL SCAN ANOMALI & RAPIKAN OTOMATIS GUDANG FILE -->
    <div id="modal-scan-organize-docs" class="modal-overlay hidden">
      <div class="modal-card modal-card-wide" style="max-width: 780px; width: 95%; max-height: 90vh; display: flex; flex-direction: column;">
        <div class="modal-header" style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e2e8f0;flex-shrink:0;">
          <div>
            <h3 style="margin:0;font-size:16px;color:#0f172a;display:flex;align-items:center;gap:7px;">
              ${uiIcon('fileSearch', 17)}<span>Pemindaian Anomali &amp; Perapihan Otomatis Gudang File</span>
            </h3>
            <p style="margin:3px 0 0;font-size:12px;color:#64748b;">
              Mendeteksi dokumen yang salah folder, kategori kurang tepat, atau nama file belum rapi. Perubahan hanya dijalankan setelah Anda setujui.
            </p>
          </div>
          <button type="button" id="btn-close-gd-scan" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>

        <div id="gd-scan-summary-bar" style="margin-top:12px;padding:10px 12px;border-radius:8px;background:#f8fafc;border:1px solid #e2e8f0;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;flex-shrink:0;"></div>

        <div id="gd-scan-progress-wrap" class="hidden" style="margin-top:10px;background:#eff6ff;border:1px solid #bfdbfe;border-radius:8px;padding:9px 12px;flex-shrink:0;">
          <div style="display:flex;justify-content:space-between;font-size:12px;font-weight:600;color:#1d4ed8;margin-bottom:5px;">
            <span id="gd-scan-progress-label">Merapikan berkas...</span>
            <span id="gd-scan-progress-pct">0%</span>
          </div>
          <div style="height:7px;background:#dbeafe;border-radius:99px;overflow:hidden;">
            <div id="gd-scan-progress-bar" style="height:100%;width:0%;background:#1e3a5f;transition:width 0.2s;"></div>
          </div>
        </div>

        <div id="gd-scan-list" style="flex:1;min-height:140px;overflow-y:auto;margin:12px 0;display:flex;flex-direction:column;gap:8px;"></div>

        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;padding-top:10px;border-top:1px solid #e2e8f0;flex-shrink:0;">
          <span id="gd-scan-selected-info" style="font-size:12px;color:#475569;font-weight:600;">0 anomali disetujui</span>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button type="button" id="btn-gd-scan-rescan" class="btn btn-sm btn-secondary">${uiIcon('refresh', 13)}<span>Pindai Ulang</span></button>
            <button type="button" id="btn-cancel-gd-scan" class="btn btn-sm btn-secondary">Batal</button>
            <button type="button" id="btn-gd-scan-apply" class="btn btn-sm doc-vault-btn-navy">${uiIcon('checkCircle', 13)}<span>Setujui &amp; Rapikan Terpilih</span></button>
          </div>
        </div>
      </div>
    </div>

    <!-- MODAL KONFIRMASI HAPUS -->
    <div id="modal-delete-general-doc" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 450px; width: 92%;">
        <div class="modal-header" style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e2e8f0;">
          <h3 style="margin:0;font-size:16px;color:#b91c1c;display:flex;align-items:center;gap:6px;">${uiIcon('trash', 16)}<span>Konfirmasi Hapus Dokumen</span></h3>
          <button type="button" id="btn-close-gd-del" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div style="padding:14px 0;font-size:13px;color:#334155;">
          <p style="margin:0 0 10px 0;">Anda yakin ingin menghapus arsip dokumen berikut secara permanen dari penyimpanan cloud?</p>
          <div id="gd-del-detail-box" style="background:#fef2f2;border:1px solid #fecaca;border-radius:6px;padding:10px 12px;font-size:12.5px;color:#7f1d1d;"></div>
        </div>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" id="btn-cancel-gd-del" class="btn btn-sm btn-secondary">Batal</button>
          <button type="button" id="btn-confirm-gd-del" class="btn btn-sm btn-danger">${uiIcon('trash', 13)}<span>Ya, Hapus</span></button>
        </div>
      </div>
    </div>

    <!-- MODAL BUAT / UBAH FOLDER PENYIMPANAN -->
    <div id="modal-gd-folder" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 480px; width: 94%;">
        <div class="modal-header" style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e2e8f0;">
          <h3 id="gd-fld-modal-title" style="margin:0;font-size:16px;color:#0f172a;display:flex;align-items:center;gap:7px;">${uiIcon('vault', 16)}<span>Buat Folder Baru</span></h3>
          <button type="button" id="btn-close-gd-fld" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <form id="form-gd-folder" style="display:flex;flex-direction:column;gap:10px;padding-top:12px;">
          <input type="hidden" id="gd-fld-mode" value="create">
          <input type="hidden" id="gd-fld-old-name" value="">
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Nama Folder (maks 48 karakter)</label>
            <input type="text" id="gd-fld-name" class="form-control" required maxlength="48" placeholder="Contoh: Dokumentasi MPLS 2026">
            <div id="gd-fld-slug-preview" style="font-size:11px;color:#2563eb;margin-top:4px;">Folder Google Drive: 05_Gudang_Dokumen/...</div>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Kelompok Jenis Utama</label>
              <select id="gd-fld-group" class="form-control">
                <option value="documents">Dokumen</option>
                <option value="images">Gambar &amp; Foto</option>
                <option value="media">Audio &amp; Video</option>
                <option value="archives">Arsip &amp; File Lain</option>
              </select>
            </div>
            <div>
              <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Kategori Default</label>
              <select id="gd-fld-category" class="form-control">
                ${GENERAL_DOC_CATEGORIES.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('')}
              </select>
            </div>
          </div>
          <div>
            <label style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Keterangan Singkat (opsional)</label>
            <input type="text" id="gd-fld-desc" class="form-control" maxlength="160" placeholder="Keterangan isi folder...">
          </div>
          <div style="display:flex;justify-content:flex-end;gap:8px;padding-top:6px;">
            <button type="button" id="btn-cancel-gd-fld" class="btn btn-sm btn-secondary">Batal</button>
            <button type="submit" class="btn btn-sm doc-vault-btn-navy">${uiIcon('save', 13)}<span>Simpan Folder</span></button>
          </div>
        </form>
      </div>
    </div>

    <!-- MODAL ATUR KAPASITAS PENYIMPANAN -->
    <div id="gd-capacity-modal" class="modal-overlay hidden">
      <div class="modal-card" style="max-width: 460px; width: 94%;">
        <div class="modal-header" style="display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e2e8f0;">
          <h3 style="margin:0;font-size:16px;color:#0f172a;display:flex;align-items:center;gap:7px;">
            ${googleDriveSvg(16)}<span>Atur Total Kapasitas Penyimpanan</span>
          </h3>
          <button type="button" id="btn-close-gd-cap" class="btn btn-sm btn-secondary btn-square-sm" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <form id="form-gd-capacity" style="display:flex;flex-direction:column;gap:12px;padding-top:12px;">
          <div style="font-size:12.5px;color:#475569;line-height:1.5;">
            Sesuaikan total kuota ruang akun Google Drive / Cloud Anda agar sisa ruang kosong dihitung akurat.
          </div>
          <div>
            <div style="font-size:11.5px;font-weight:700;color:#334155;margin-bottom:6px;">Pilih Paket Kuota Cepat:</div>
            <div style="display:flex;flex-wrap:wrap;gap:6px;">
              ${STORAGE_CAPACITY_PRESETS_GB.map(presetGb => {
                const label = presetGb >= 1024 ? `${presetGb / 1024} TB (${presetGb} GB)` : `${presetGb} GB${presetGb === 15 ? ' (Standar)' : ''}`;
                const isAct = Number(configuredCapGb) === presetGb;
                return `<button type="button" class="btn btn-sm ${isAct ? 'btn-primary' : 'btn-secondary'}" data-gd-cap-preset="${presetGb}" style="font-size:11.5px;">${label}</button>`;
              }).join('')}
            </div>
          </div>
          <div>
            <label for="gd-capacity-gb-input" style="display:block;font-size:12px;font-weight:600;color:#334155;margin-bottom:4px;">Total Kapasitas (dalam GB)</label>
            <input type="number" id="gd-capacity-gb-input" class="form-control" min="1" max="100000" step="any" value="${configuredCapGb}" required>
            <div style="font-size:11px;color:#64748b;margin-top:4px;">Contoh: 15 (Gratis), 400 (Google One 400 GB), 1024 (1 TB), 5120 (5 TB). Catatan: kuota asli dibaca otomatis bila <code>code.gs</code> terbaru sudah terpasang.</div>
          </div>
          <div style="display:flex;justify-content:flex-end;gap:8px;padding-top:4px;">
            <button type="button" id="btn-cancel-gd-cap" class="btn btn-sm btn-secondary">Batal</button>
            <button type="submit" id="btn-gd-save-capacity" class="btn btn-sm doc-vault-btn-navy">${uiIcon('save', 13)}<span>Simpan Kapasitas</span></button>
          </div>
        </form>
      </div>
    </div>
  `;

  const scrollPageEl = container.querySelector('#gd-scroll-page');
  if (scrollPageEl && prevScrollTop > 0) {
    scrollPageEl.scrollTop = prevScrollTop;
  }

  bindGeneralDocsEvents(container, { canDelete, filtered, allDocs, driveRootUrl });
}

function renderDocRowHtml(doc, { canDelete = false, selected = false } = {}) {
  const glyph = getFileSquareGlyph(doc.fileKind, doc.fileName);
  const folderLabel = String(doc.folder || '').trim();
  const catLabel = String(doc.kategori || 'Umum / Lainnya').trim();
  const tagsHtml = Array.isArray(doc.tags) && doc.tags.length > 0
    ? doc.tags.slice(0, 3).map(t => `<span class="doc-vault-tag">${escapeHtml(t)}</span>`).join('')
    : '';
  const statusPill = doc.driveSynced
    ? `<span class="doc-vault-status-pill is-synced" title="Tersimpan di Google Drive">${uiIcon('cloudCheck', 12)}<span>Drive OK</span></span>`
    : `<span class="doc-vault-status-pill is-local" title="${escapeHtml(doc.driveError || 'Tersimpan di Cloud Lokal')}">${uiIcon('cloud', 12)}<span>Cloud Lokal</span></span>`;
  const thumbSrc = doc.fileKind === 'image' ? (doc.thumbDataUrl || localImageThumbMap.get(doc.id) || '') : '';
  const typeCellHtml = doc.fileKind === 'image'
    ? `<div class="doc-vault-row-thumb ${thumbSrc ? 'is-loaded' : 'is-loading'} gd-act-preview" data-id="${escapeHtml(doc.id)}" data-thumb-doc-id="${escapeHtml(doc.id)}" data-needs-cloud-thumb="${thumbSrc ? '0' : '1'}" title="Klik untuk pratinjau gambar">${thumbSrc ? `<img src="${escapeHtml(thumbSrc)}" alt="${escapeHtml(doc.judul || doc.fileName)}" loading="lazy">` : `<span class="doc-vault-file-icon ${glyph.cls}">${escapeHtml(glyph.code)}</span>`}</div>`
    : `<span class="doc-vault-file-icon ${glyph.cls}" title="${escapeHtml(doc.fileName || '')}">${escapeHtml(glyph.code)}</span>`;

  return `
    <tr class="${selected ? 'is-selected' : ''}" data-doc-id="${escapeHtml(doc.id)}">
      <td style="text-align:center;">
        <input type="checkbox" class="gd-row-check" data-id="${escapeHtml(doc.id)}" ${selected ? 'checked' : ''} aria-label="Pilih ${escapeHtml(doc.judul)}">
      </td>
      <td>${typeCellHtml}</td>
      <td class="doc-vault-code-cell">${escapeHtml(doc.kodeDokumen || '-')}</td>
      <td>
        <div class="doc-vault-doc-title">${escapeHtml(doc.judul || '-')}</div>
        <div class="doc-vault-doc-sub">${escapeHtml(doc.fileName || '-')}</div>
        ${tagsHtml ? `<div class="doc-vault-tag-row">${tagsHtml}</div>` : ''}
      </td>
      <td>
        <div class="doc-vault-folder-row">
          ${uiIcon('folder', 13)}
          <span>${escapeHtml(folderLabel || catLabel)}</span>
        </div>
        <div style="margin-top:4px;display:flex;gap:4px;flex-wrap:wrap;">
          <span class="doc-vault-cat-chip">${escapeHtml(catLabel)}</span>
        </div>
      </td>
      <td class="doc-vault-size-cell">${formatGeneralDocSize(doc.fileSizeBytes)}</td>
      <td>
        <div style="font-size:12.5px;font-weight:600;color:#0f172a;">${formatReadableDate(doc.uploadedAt || doc.createdAt)}</div>
        <div style="font-size:11.5px;color:#64748b;">${escapeHtml(doc.createdByName || doc.createdBy || '-')}</div>
      </td>
      <td>
        <div style="display:flex;flex-direction:column;gap:3px;align-items:flex-start;">
          ${statusPill}
          ${doc.driveUrl ? `<a href="${escapeHtml(doc.driveUrl)}" target="_blank" rel="noopener" class="doc-vault-drive-link">Buka Drive</a>` : ''}
        </div>
      </td>
      <td style="text-align:right;">
        <div class="doc-vault-row-actions">
          <button type="button" class="doc-vault-icon-act gd-act-preview" data-id="${escapeHtml(doc.id)}" title="Pratinjau Dokumen">${uiIcon('eye', 14)}</button>
          <button type="button" class="doc-vault-icon-act gd-act-download" data-id="${escapeHtml(doc.id)}" title="Unduh Berkas">${uiIcon('download', 14)}</button>
          <button type="button" class="doc-vault-icon-act gd-act-edit" data-id="${escapeHtml(doc.id)}" title="Edit Info / Folder">${uiIcon('edit', 14)}</button>
          ${!doc.driveSynced ? `<button type="button" class="doc-vault-icon-act gd-act-drive" data-id="${escapeHtml(doc.id)}" title="Kirim ke Google Drive">${uiIcon('cloudUpload', 14)}</button>` : ''}
          ${canDelete ? `<button type="button" class="doc-vault-icon-act is-danger gd-act-delete" data-id="${escapeHtml(doc.id)}" title="Hapus Dokumen">${uiIcon('trash', 14)}</button>` : ''}
        </div>
      </td>
    </tr>
  `;
}

function renderDocCardHtml(doc, { canDelete = false, selected = false } = {}) {
  const glyph = getFileSquareGlyph(doc.fileKind, doc.fileName);
  const typeMeta = getGeneralDocTypeMeta(doc.fileKind, doc.fileName);
  const folderLabel = String(doc.folder || '').trim();
  const catLabel = String(doc.kategori || 'Umum / Lainnya').trim();
  const tagsHtml = Array.isArray(doc.tags) && doc.tags.length > 0
    ? doc.tags.slice(0, 3).map(t => `<span class="doc-vault-tag">${escapeHtml(t)}</span>`).join('')
    : '';
  const statusPill = doc.driveSynced
    ? `<span class="doc-vault-status-pill is-synced">${uiIcon('cloudCheck', 11)}<span>Drive OK</span></span>`
    : `<span class="doc-vault-status-pill is-local">${uiIcon('cloud', 11)}<span>Cloud Lokal</span></span>`;

  const thumbSrc = doc.fileKind === 'image' ? (doc.thumbDataUrl || localImageThumbMap.get(doc.id) || '') : '';

  return `
    <article class="doc-vault-doc-card ${selected ? 'is-selected' : ''}" data-doc-id="${escapeHtml(doc.id)}">
      <div class="doc-vault-card-top">
        <div style="display:flex;align-items:center;gap:8px;min-width:0;">
          <input type="checkbox" class="gd-row-check" data-id="${escapeHtml(doc.id)}" ${selected ? 'checked' : ''} aria-label="Pilih ${escapeHtml(doc.judul)}">
          <span class="doc-vault-file-icon ${glyph.cls}">${escapeHtml(glyph.code)}</span>
          <div style="min-width:0;">
            <div class="doc-vault-card-code">${escapeHtml(doc.kodeDokumen || '-')}</div>
            <div class="doc-vault-card-ext">${escapeHtml(typeMeta.extLabel)} • ${formatGeneralDocSize(doc.fileSizeBytes)}</div>
          </div>
        </div>
        ${statusPill}
      </div>

      <div class="doc-vault-card-body">
        ${doc.fileKind === 'image' ? `
          <div class="doc-vault-card-thumb ${thumbSrc ? 'is-loaded' : 'is-loading'} gd-act-preview" data-id="${escapeHtml(doc.id)}" data-thumb-doc-id="${escapeHtml(doc.id)}" data-needs-cloud-thumb="${thumbSrc ? '0' : '1'}" title="Klik untuk pratinjau penuh">
            ${thumbSrc
              ? `<img src="${escapeHtml(thumbSrc)}" alt="${escapeHtml(doc.judul || doc.fileName)}" loading="lazy">`
              : `<div class="doc-vault-thumb-skeleton">${uiIcon('image', 20)}<span>Memuat pratinjau...</span></div>`}
          </div>
        ` : `
          <div class="doc-vault-card-nonimg-media gd-act-preview" data-id="${escapeHtml(doc.id)}" title="Klik untuk pratinjau dokumen">
            <span class="doc-vault-file-icon ${glyph.cls}">${escapeHtml(glyph.code)}</span>
          </div>
        `}
        <div class="doc-vault-card-text">
          <h3 class="doc-vault-card-title" title="${escapeHtml(doc.judul || '')}">${escapeHtml(doc.judul || '-')}</h3>
          <div class="doc-vault-card-filename" title="${escapeHtml(doc.fileName || '')}">${escapeHtml(doc.fileName || '-')}</div>
          <div class="doc-vault-card-meta-chips">
            <span class="doc-vault-mobile-inline-meta">${escapeHtml(typeMeta.extLabel)} &bull; ${formatGeneralDocSize(doc.fileSizeBytes)}</span>
            ${folderLabel ? `<span class="doc-vault-folder-pill">${uiIcon('folder', 11)}<span>${escapeHtml(folderLabel)}</span></span>` : ''}
            <span class="doc-vault-cat-chip">${escapeHtml(catLabel)}</span>
          </div>
          ${tagsHtml ? `<div class="doc-vault-tag-row" style="margin-top:6px;">${tagsHtml}</div>` : ''}
        </div>
      </div>

      <div class="doc-vault-card-foot">
        <div class="doc-vault-card-date">
          <span>${formatReadableDate(doc.uploadedAt || doc.createdAt)}</span>
          <span>•</span>
          <span>${escapeHtml(doc.createdByName || doc.createdBy || '-')}</span>
        </div>
        <div class="doc-vault-row-actions">
          <button type="button" class="doc-vault-icon-act gd-act-preview" data-id="${escapeHtml(doc.id)}" title="Pratinjau Dokumen">${uiIcon('eye', 14)}</button>
          <button type="button" class="doc-vault-icon-act gd-act-download" data-id="${escapeHtml(doc.id)}" title="Unduh Berkas">${uiIcon('download', 14)}</button>
          <button type="button" class="doc-vault-icon-act gd-act-edit" data-id="${escapeHtml(doc.id)}" title="Edit Info / Folder">${uiIcon('edit', 14)}</button>
          ${!doc.driveSynced ? `<button type="button" class="doc-vault-icon-act gd-act-drive" data-id="${escapeHtml(doc.id)}" title="Kirim ke Google Drive">${uiIcon('cloudUpload', 14)}</button>` : ''}
          ${canDelete ? `<button type="button" class="doc-vault-icon-act is-danger gd-act-delete" data-id="${escapeHtml(doc.id)}" title="Hapus Dokumen">${uiIcon('trash', 14)}</button>` : ''}
        </div>
      </div>
    </article>
  `;
}

async function hydrateMissingImageThumbnails(container, docs = []) {
  const pendingEls = [...container.querySelectorAll('[data-needs-cloud-thumb="1"]')];
  if (pendingEls.length === 0) return;

  const docsById = new Map((Array.isArray(docs) ? docs : []).filter(d => d?.id).map(d => [d.id, d]));
  const queuedIds = new Set();
  const queue = [];
  let activeCount = 0;

  const paintThumbToDom = (docId, thumbDataUrl) => {
    container.querySelectorAll(`[data-thumb-doc-id="${CSS.escape(docId)}"]`).forEach(el => {
      el.setAttribute('data-needs-cloud-thumb', '0');
      el.classList.remove('is-loading');
      el.classList.add('is-loaded');
      el.innerHTML = `<img src="${escapeHtml(thumbDataUrl)}" alt="Pratinjau gambar" loading="lazy">`;
    });
  };

  const pump = () => {
    while (activeCount < 3 && queue.length > 0 && container.isConnected) {
      const docId = queue.shift();
      const doc = docsById.get(docId);
      if (!doc) continue;
      activeCount += 1;
      (async () => {
        try {
          const cachedThumb = doc.thumbDataUrl || localImageThumbMap.get(docId);
          if (cachedThumb) {
            paintThumbToDom(docId, cachedThumb);
            return;
          }
          const rec = await resolveGeneralDocBinary(doc);
          if (!rec?.fileBase64 || !container.isConnected) return;
          const mime = rec.mimeType || getGeneralDocMimeFromName(doc.fileName, 'image/jpeg');
          const thumbDataUrl = await createImageThumbDataUrlFromBase64(rec.fileBase64, mime);
          if (!thumbDataUrl || !container.isConnected) return;
          rememberLocalImageThumb(docId, thumbDataUrl);
          paintThumbToDom(docId, thumbDataUrl);

          if (getStoredAuthToken() && !doc.thumbDataUrl && !thumbBackfilledSet.has(docId)) {
            thumbBackfilledSet.add(docId);
            updateGeneralDocCloud({ docId, patch: { thumbDataUrl } }).then((upRes) => {
              if (upRes?.ok && upRes.item) {
                store.upsertGeneralDocLocal(upRes.item);
              }
            }).catch(() => {});
          }
        } catch {}
      })().finally(() => {
        activeCount -= 1;
        pump();
      });
    }
  };

  const enqueueId = (docId) => {
    if (!docId || queuedIds.has(docId)) return;
    queuedIds.add(docId);
    queue.push(docId);
    pump();
  };

  if (typeof IntersectionObserver === 'function') {
    const observer = new IntersectionObserver((entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const id = entry.target?.getAttribute?.('data-thumb-doc-id');
        if (id) enqueueId(id);
        observer.unobserve(entry.target);
      }
    }, { rootMargin: '220px' });
    pendingEls.forEach(el => observer.observe(el));
  } else {
    pendingEls.forEach(el => enqueueId(el.getAttribute('data-thumb-doc-id')));
  }
}

function bindGeneralDocsEvents(container, { canDelete, filtered, allDocs, driveRootUrl }) {
  void hydrateMissingImageThumbnails(container, filtered);
  const syncBulkBarUi = () => {
    const bulkBar = container.querySelector('#doc-vault-bulk-bar');
    const countEl = container.querySelector('#gd-bulk-count');
    if (bulkBar) bulkBar.classList.toggle('hidden', selectedDocIds.size === 0);
    if (countEl) countEl.textContent = `${selectedDocIds.size} dokumen dipilih`;
  };

  // Search & Filter controls
  const searchInp = container.querySelector('#gd-search-input');
  searchInp?.addEventListener('input', (e) => {
    docSearchQuery = e.target.value;
    const pos = e.target.selectionStart || docSearchQuery.length;
    renderGeneralDocsView(container);
    const reInp = container.querySelector('#gd-search-input');
    if (reInp) {
      reInp.focus();
      try { reInp.setSelectionRange(pos, pos); } catch {}
    }
  });

  container.querySelectorAll('[data-gd-group]').forEach(btn => {
    btn.onclick = () => {
      docTypeGroupFilter = btn.dataset.gdGroup || 'all';
      renderGeneralDocsView(container);
    };
  });

  container.querySelectorAll('[data-gd-kind]').forEach(btn => {
    btn.onclick = () => {
      docKindFilter = btn.dataset.gdKind || 'all';
      renderGeneralDocsView(container);
    };
  });

  container.querySelector('#btn-gd-toggle-folders')?.addEventListener('click', () => {
    docFoldersCollapsed = !docFoldersCollapsed;
    renderGeneralDocsView(container);
  });
  container.querySelector('#btn-gd-exit-folder')?.addEventListener('click', () => {
    docFolderFilter = 'all';
    renderGeneralDocsView(container);
  });
  container.querySelector('#btn-gd-show-unfoldered')?.addEventListener('click', () => {
    docFolderFilter = '__none__';
    renderGeneralDocsView(container);
  });
  container.querySelectorAll('[data-open-folder]').forEach(card => {
    card.addEventListener('click', (e) => {
      if (e.target.closest('.gd-folder-actions, .gd-folder-link')) return;
      docFolderFilter = card.dataset.openFolder || 'all';
      renderGeneralDocsView(container);
    });
  });

  // Modal Buat / Rename Folder + Hapus Folder Kosong
  const folderModal = container.querySelector('#modal-gd-folder');
  const fldNameInp = container.querySelector('#gd-fld-name');
  const fldSlugPrev = container.querySelector('#gd-fld-slug-preview');
  const updateSlugPreview = () => {
    const cleaned = sanitizeDriveCompatibleFolderName(fldNameInp?.value || '', '');
    const slug = cleaned ? cleaned.replace(/\s+/g, '_') : '...';
    if (fldSlugPrev) fldSlugPrev.textContent = `Subfolder Google Drive: 05_Gudang_Dokumen/${slug}`;
  };
  fldNameInp?.addEventListener('input', updateSlugPreview);

  const openCreateFolderModal = () => {
    if (!folderModal) return;
    container.querySelector('#gd-fld-modal-title').innerHTML = `${uiIcon('vault', 16)}<span>Buat Folder Penyimpanan Baru</span>`;
    container.querySelector('#gd-fld-mode').value = 'create';
    container.querySelector('#gd-fld-old-name').value = '';
    if (fldNameInp) fldNameInp.value = '';
    container.querySelector('#gd-fld-group').value = docTypeGroupFilter !== 'all' ? docTypeGroupFilter : 'documents';
    container.querySelector('#gd-fld-category').value = docCategoryFilter !== 'all' ? docCategoryFilter : 'Umum / Lainnya';
    container.querySelector('#gd-fld-desc').value = '';
    updateSlugPreview();
    folderModal.classList.remove('hidden');
    fldNameInp?.focus();
  };
  container.querySelector('#btn-gd-new-folder')?.addEventListener('click', openCreateFolderModal);
  container.querySelector('#btn-gd-new-folder-inline')?.addEventListener('click', openCreateFolderModal);
  container.querySelector('#btn-gd-mobile-folder')?.addEventListener('click', openCreateFolderModal);
  const closeFolderModal = () => folderModal?.classList.add('hidden');
  container.querySelector('#btn-close-gd-fld')?.addEventListener('click', closeFolderModal);
  container.querySelector('#btn-cancel-gd-fld')?.addEventListener('click', closeFolderModal);

  container.querySelectorAll('.gd-folder-rename').forEach(btn => {
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      const fname = btn.dataset.folderName || '';
      const existing = (store.getGeneralDocFolders?.() || []).find(f => f.name.toLowerCase() === fname.toLowerCase());
      container.querySelector('#gd-fld-modal-title').innerHTML = `${uiIcon('edit', 16)}<span>Ganti Nama Folder</span>`;
      container.querySelector('#gd-fld-mode').value = 'rename';
      container.querySelector('#gd-fld-old-name').value = fname;
      if (fldNameInp) fldNameInp.value = fname;
      container.querySelector('#gd-fld-group').value = existing?.group || 'documents';
      container.querySelector('#gd-fld-category').value = existing?.kategori || 'Umum / Lainnya';
      container.querySelector('#gd-fld-desc').value = existing?.description || '';
      updateSlugPreview();
      folderModal?.classList.remove('hidden');
      fldNameInp?.focus();
    });
  });

  container.querySelectorAll('.gd-folder-delete').forEach(btn => {
    btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      const fname = btn.dataset.folderName || '';
      if (!fname) return;
      const next = store.removeGeneralDocFolderLocal(fname);
      if (getStoredAuthToken()) {
        try {
          const res = await saveGeneralDocFoldersCloud(next);
          if (res?.syncRev) setLastKnownSyncRev(res.syncRev);
        } catch {}
      }
      if (docFolderFilter.toLowerCase() === fname.toLowerCase()) docFolderFilter = 'all';
      renderGeneralDocsView(container);
      showToast(`Folder "${fname}" dihapus.`, 'info');
    });
  });

  container.querySelector('#form-gd-folder')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const mode = container.querySelector('#gd-fld-mode')?.value || 'create';
    const oldName = container.querySelector('#gd-fld-old-name')?.value || '';
    const rawName = fldNameInp?.value || '';
    const cleanName = sanitizeDriveCompatibleFolderName(rawName, '');
    if (!cleanName) {
      showToast('Nama folder wajib diisi (huruf/angka).', 'warning');
      return;
    }
    const group = container.querySelector('#gd-fld-group')?.value || 'documents';
    const kategori = container.querySelector('#gd-fld-category')?.value || 'Umum / Lainnya';
    const description = String(container.querySelector('#gd-fld-desc')?.value || '').trim();

    let nextFolders;
    if (mode === 'rename' && oldName && oldName.toLowerCase() !== cleanName.toLowerCase()) {
      const affectedIds = allDocs
        .filter(d => String(d?.folder || '').trim().toLowerCase() === oldName.toLowerCase())
        .map(d => d.id);
      if (affectedIds.length > 0 && getStoredAuthToken()) {
        const upRes = await updateGeneralDocCloud({ docIds: affectedIds, patch: { folder: cleanName } });
        if (!upRes?.ok) {
          showToast(upRes?.error || 'Gagal memindahkan berkas ke nama folder baru.', 'error');
          return;
        }
      }
      store.renameGeneralDocFolderLocal(oldName, cleanName);
      nextFolders = store.upsertGeneralDocFolderLocal({ name: cleanName, group, kategori, description });
      if (docFolderFilter.toLowerCase() === oldName.toLowerCase()) {
        docFolderFilter = cleanName;
      }
    } else {
      nextFolders = store.upsertGeneralDocFolderLocal({ name: cleanName, group, kategori, description });
    }

    if (getStoredAuthToken() && nextFolders) {
      try {
        const fRes = await saveGeneralDocFoldersCloud(nextFolders);
        if (fRes?.ok && Array.isArray(fRes.generalDocFolders)) {
          store.setState({ generalDocFolders: fRes.generalDocFolders }, false);
          store.saveGeneralDocFolders(fRes.generalDocFolders);
          if (fRes.syncRev) setLastKnownSyncRev(fRes.syncRev);
        }
      } catch {}
    }
    closeFolderModal();
    renderGeneralDocsView(container);
    showToast(`Folder "${cleanName}" siap digunakan.`, 'success');
  });

  container.querySelectorAll('[data-gd-view]').forEach(btn => {
    btn.onclick = () => {
      const nextView = btn.dataset.gdView === 'card' ? 'card' : 'list';
      if (nextView === docViewMode) return;
      persistViewMode(nextView);
      renderGeneralDocsView(container);
    };
  });

  container.querySelector('#gd-filter-category')?.addEventListener('change', (e) => {
    docCategoryFilter = e.target.value;
    renderGeneralDocsView(container);
  });
  container.querySelector('#gd-filter-folder')?.addEventListener('change', (e) => {
    docFolderFilter = e.target.value;
    renderGeneralDocsView(container);
  });
  container.querySelector('#gd-filter-year')?.addEventListener('change', (e) => {
    docYearFilter = e.target.value;
    renderGeneralDocsView(container);
  });
  container.querySelector('#gd-sort-select')?.addEventListener('change', (e) => {
    docSortBy = e.target.value;
    renderGeneralDocsView(container);
  });

  container.querySelector('#btn-gd-drive-portal')?.addEventListener('click', () => {
    if (driveRootUrl) {
      window.open(driveRootUrl, '_blank', 'noopener');
    } else {
      showToast('Folder Google Drive sekolah belum terhubung. Atur webhook Drive di Profil / Pengaturan.', 'info');
    }
  });

  const closeCapModal = () => container.querySelector('#gd-capacity-modal')?.classList.add('hidden');
  container.querySelector('#btn-gd-config-capacity')?.addEventListener('click', () => {
    const capModal = container.querySelector('#gd-capacity-modal');
    const capInp = container.querySelector('#gd-capacity-gb-input');
    const curGb = getConfiguredStorageCapacityGb(store.getState().schoolProfile);
    if (capInp) capInp.value = String(curGb);
    capModal?.querySelectorAll('[data-gd-cap-preset]').forEach(b => {
      const act = Number(b.dataset.gdCapPreset) === Number(curGb);
      b.classList.toggle('btn-primary', act);
      b.classList.toggle('btn-secondary', !act);
    });
    capModal?.classList.remove('hidden');
    capInp?.focus();
  });
  container.querySelector('#btn-close-gd-cap')?.addEventListener('click', closeCapModal);
  container.querySelector('#btn-cancel-gd-cap')?.addEventListener('click', closeCapModal);
  container.querySelectorAll('[data-gd-cap-preset]').forEach(btn => {
    btn.addEventListener('click', () => {
      const val = Number(btn.dataset.gdCapPreset);
      const capInp = container.querySelector('#gd-capacity-gb-input');
      if (capInp && Number.isFinite(val) && val > 0) capInp.value = String(val);
      container.querySelectorAll('[data-gd-cap-preset]').forEach(b => {
        const act = Number(b.dataset.gdCapPreset) === val;
        b.classList.toggle('btn-primary', act);
        b.classList.toggle('btn-secondary', !act);
      });
    });
  });
  container.querySelector('#form-gd-capacity')?.addEventListener('submit', (e) => {
    e.preventDefault();
    const rawVal = Number(container.querySelector('#gd-capacity-gb-input')?.value);
    if (!Number.isFinite(rawVal) || rawVal <= 0) {
      showToast('Masukkan angka kapasitas dalam GB minimal 1 GB.', 'warning');
      return;
    }
    const savedGb = saveConfiguredStorageCapacityGb(rawVal);
    closeCapModal();
    renderGeneralDocsView(container);
    showToast(`✓ Total kapasitas penyimpanan diatur ke ${formatStorageCapacitySize(savedGb * BYTES_PER_GB)}.`, 'success');
  });

  const runSyncLiveDriveQuota = async ({ force = false, silent = false } = {}) => {
    if (!getStoredAuthToken()) {
      if (!silent) showToast('Login ruang kerja terlebih dahulu untuk membaca kuota Google Drive.', 'warning');
      return;
    }
    const syncBtn = container.querySelector('#btn-gd-sync-quota');
    const origHtml = syncBtn ? syncBtn.innerHTML : '';
    if (syncBtn && !silent) {
      syncBtn.disabled = true;
      syncBtn.innerHTML = `${uiIcon('loader', 13, 'spin-icon')}<span>Mengecek Drive...</span>`;
    }
    try {
      const res = await fetchDriveStorageQuotaCloud({ force });
      if (res?.driveStatus && typeof store.setAuthSessionData === 'function') {
        store.setAuthSessionData({ driveStatus: res.driveStatus });
      }
      if (res?.ok && res.storageQuota?.limitBytes > 0) {
        driveQuotaNeedGasUpdate = false;
        driveQuotaLastError = '';
        if (!silent) {
          showToast(
            `✓ Kuota Live Google Drive: terpakai ${formatStorageCapacitySize(res.storageQuota.usedBytes)} dari ${formatStorageCapacitySize(res.storageQuota.limitBytes)} (Kosong ${formatStorageCapacitySize(res.storageQuota.freeBytes)}).`,
            'success'
          );
        }
        const hasOpenModal = Boolean(document.querySelector('.modal-overlay:not(.hidden), .gd-modal-backdrop:not(.hidden)'));
        if (document.body.contains(container) && container.querySelector('#gd-scroll-page') && !(silent && hasOpenModal)) {
          renderGeneralDocsView(container);
        }
      } else {
        driveQuotaNeedGasUpdate = Boolean(res?.needGasUpdate);
        driveQuotaLastError = res?.needGasUpdate ? '' : String(res?.error || '');
        if (!silent) {
          showToast(res?.error || 'Belum dapat membaca kuota live Google Drive.', res?.needGasUpdate ? 'warning' : 'error');
        }
        const hasOpenModal = Boolean(document.querySelector('.modal-overlay:not(.hidden), .gd-modal-backdrop:not(.hidden)'));
        if (document.body.contains(container) && container.querySelector('#gd-scroll-page') && !(silent && hasOpenModal)) {
          renderGeneralDocsView(container);
        }
      }
    } catch (err) {
      if (!silent) showToast(`Gagal cek kuota Drive: ${err.message}`, 'error');
    } finally {
      if (syncBtn && document.body.contains(syncBtn) && !silent) {
        syncBtn.disabled = false;
        syncBtn.innerHTML = origHtml;
      }
    }
  };

  container.querySelector('#btn-gd-sync-quota')?.addEventListener('click', () => {
    lastAutoQuotaFetchAt = Date.now();
    runSyncLiveDriveQuota({ force: true, silent: false });
  });

  // Auto-tarik kuota live Google Drive di background (maksimal tiap 5 menit sekali)
  if (getStoredAuthToken() && store.getState().driveStatus?.configured && (Date.now() - lastAutoQuotaFetchAt > 5 * 60 * 1000)) {
    lastAutoQuotaFetchAt = Date.now();
    setTimeout(() => {
      if (document.body.contains(container) && container.querySelector('#gd-scroll-page')) {
        runSyncLiveDriveQuota({ force: false, silent: true });
      }
    }, 150);
  }

  // Refresh from cloud
  container.querySelector('#btn-gd-refresh')?.addEventListener('click', async () => {
    if (!getStoredAuthToken()) {
      renderGeneralDocsView(container);
      showToast('Tampilan Gudang Dokumen disegarkan.', 'info');
      return;
    }
    try {
      const boot = await fetchWorkspaceBootstrap(store.getActiveUnitId());
      if (boot?.ok) {
        store.applyRemoteBootstrap(boot);
        if (boot.syncRev) setLastKnownSyncRev(boot.syncRev);
        renderGeneralDocsView(container);
        showToast('Daftar Gudang Dokumen diperbarui dari cloud.', 'success');
      } else {
        showToast(boot?.error || 'Gagal menyegarkan data cloud.', 'error');
      }
    } catch (err) {
      showToast('Gagal menyegarkan: ' + err.message, 'error');
    }
  });

  // Bulk checkboxes (works across both List & Card modes)
  container.querySelector('#gd-check-all')?.addEventListener('change', (e) => {
    const checked = Boolean(e.target.checked);
    filtered.forEach(d => {
      if (checked) selectedDocIds.add(d.id);
      else selectedDocIds.delete(d.id);
    });
    container.querySelectorAll('.gd-row-check').forEach(cb => {
      cb.checked = checked;
      cb.closest('tr, .doc-vault-doc-card')?.classList.toggle('is-selected', checked);
    });
    syncBulkBarUi();
  });

  container.querySelectorAll('.gd-row-check').forEach(cb => {
    cb.addEventListener('change', () => {
      const id = cb.dataset.id;
      if (cb.checked) selectedDocIds.add(id);
      else selectedDocIds.delete(id);
      cb.closest('tr, .doc-vault-doc-card')?.classList.toggle('is-selected', cb.checked);
      const checkAllEl = container.querySelector('#gd-check-all');
      if (checkAllEl) {
        checkAllEl.checked = filtered.length > 0 && filtered.every(d => selectedDocIds.has(d.id));
      }
      syncBulkBarUi();
    });
  });

  container.querySelector('#btn-gd-bulk-clear')?.addEventListener('click', () => {
    selectedDocIds.clear();
    container.querySelectorAll('.gd-row-check, #gd-check-all').forEach(cb => { cb.checked = false; });
    container.querySelectorAll('tr.is-selected, .doc-vault-doc-card.is-selected').forEach(el => el.classList.remove('is-selected'));
    syncBulkBarUi();
  });

  // =========================================================================
  // MODAL UNGGAH MASSAL & FULL-PAGE DRAG-AND-DROP OVERLAY
  // =========================================================================
  const uploadModal = container.querySelector('#modal-upload-general-docs');
  const queueListEl = container.querySelector('#gd-up-queue-list');
  const queueSummaryEl = container.querySelector('#gd-up-queue-summary');
  const progWrapEl = container.querySelector('#gd-up-progress-wrap');
  const progLabelEl = container.querySelector('#gd-up-progress-label');
  const progPctEl = container.querySelector('#gd-up-progress-pct');
  const progBarEl = container.querySelector('#gd-up-progress-bar');
  const btnStartUpload = container.querySelector('#btn-gd-start-upload');
  const autoCompressChk = container.querySelector('#gd-up-auto-compress');
  const compressPresetSel = container.querySelector('#gd-up-compress-preset');
  const autoRenameChk = container.querySelector('#gd-up-auto-rename');
  const autoOrganizeChk = container.querySelector('#gd-up-auto-organize');
  const autoOrganizeNoteEl = container.querySelector('#gd-up-auto-organize-note');
  const categorySelEl = container.querySelector('#gd-up-category');
  const folderInputMainEl = container.querySelector('#gd-up-folder');
  const yearInputMainEl = container.querySelector('#gd-up-year');
  let userEditedCategory = false;
  let userEditedFolder = false;
  categorySelEl?.addEventListener('change', () => { userEditedCategory = true; });
  folderInputMainEl?.addEventListener('input', () => { userEditedFolder = true; });

  const getExistingFolderNames = () => buildGeneralDocFolderSummaries(
    store.getGeneralDocuments(),
    store.getGeneralDocFolders()
  ).map(f => f.name);

  const applyAutoOrganizeForFiles = (filesList = [], { prefillFolder = '', force = false } = {}) => {
    if (!autoOrganizeChk?.checked) {
      if (autoOrganizeNoteEl) autoOrganizeNoteEl.textContent = '';
      return;
    }
    const targetFiles = [...(filesList || [])];
    if (targetFiles.length === 0) {
      if (autoOrganizeNoteEl) autoOrganizeNoteEl.textContent = '';
      return;
    }
    const yearVal = yearInputMainEl?.value || new Date().getFullYear();
    const suggestion = suggestCategoryAndFolderForFiles(targetFiles, getExistingFolderNames(), yearVal);
    if (categorySelEl && (force || !userEditedCategory) && suggestion.category) {
      categorySelEl.value = suggestion.category;
    }
    if (folderInputMainEl && (force || !userEditedFolder) && !prefillFolder && suggestion.folder) {
      folderInputMainEl.value = suggestion.folder;
    }
    if (autoOrganizeNoteEl && suggestion.folder) {
      autoOrganizeNoteEl.textContent = suggestion.isExistingFolder
        ? `✓ Pakai folder ada: "${suggestion.folder}"`
        : `✨ Folder baru: "${suggestion.folder}"`;
    }
  };

  autoOrganizeChk?.addEventListener('change', () => {
    if (autoOrganizeChk.checked) {
      userEditedCategory = false;
      userEditedFolder = false;
      const queuedFiles = uploadQueue.map(q => q.originalFile || q.file).filter(Boolean);
      applyAutoOrganizeForFiles(queuedFiles, { force: true });
    } else if (autoOrganizeNoteEl) {
      autoOrganizeNoteEl.textContent = '';
    }
  });
  yearInputMainEl?.addEventListener('change', () => {
    if (autoOrganizeChk?.checked && !userEditedFolder && uploadQueue.length > 0) {
      const queuedFiles = uploadQueue.map(q => q.originalFile || q.file).filter(Boolean);
      applyAutoOrganizeForFiles(queuedFiles);
    }
  });
  const btnCompressAll = container.querySelector('#btn-gd-compress-all');
  const btnRestoreAll = container.querySelector('#btn-gd-restore-all');

  /** @type {Array<{uid:string, originalFile:File, file:File, originalFileName:string, originalSizeBytes:number, title:string, fileKind:string, sizeBytes:number, isCompressible:boolean, isZip:boolean, isCompressed:boolean, preferOriginal:boolean, compressPreset:string, compressing:boolean, compressProgressLabel:string, savedPct:number, previewUrl:string, error:string, status:string, uploadErr?:string}>} */
  let uploadQueue = [];
  let isUploading = false;

  const getGlobalPresetKey = () => String(compressPresetSel?.value || 'auto');

  const computeEffectiveQueueFileName = (q) => {
    const activeFile = q.file || q.originalFile;
    return autoRenameGeneralDocFile(activeFile?.name || q.originalFileName || '', {
      mimeType: activeFile?.type || '',
      fileKind: q.fileKind,
      title: q.title,
      enabled: Boolean(autoRenameChk?.checked)
    });
  };

  const formatQueueRenameCaption = (q) => {
    const res = computeEffectiveQueueFileName(q);
    if (res.skippedZip) {
      return `<span class="doc-vault-q-chip-zip">ZIP • Nama Asli Dipertahankan</span> <code>${escapeHtml(res.fileName)}</code>`;
    }
    if (autoRenameChk?.checked && res.wasRenamed) {
      return `<span class="doc-vault-q-chip-rename">Auto-Rename</span> <strong>${escapeHtml(res.fileName)}</strong> <span style="color:#94a3b8;">(Asli: ${escapeHtml(q.originalFileName || '')})</span>`;
    }
    return `<span>Nama simpan:</span> <strong>${escapeHtml(res.fileName)}</strong>`;
  };

  const renderUploadQueue = () => {
    if (!queueListEl || !queueSummaryEl) return;
    const validItems = uploadQueue.filter(q => !q.error);
    const totalSize = validItems.reduce((acc, q) => acc + (q.sizeBytes || 0), 0);
    const totalOrigSize = validItems.reduce((acc, q) => acc + (q.originalSizeBytes || q.sizeBytes || 0), 0);
    const compressingCount = uploadQueue.filter(q => q.compressing).length;
    const savedTotalBytes = Math.max(0, totalOrigSize - totalSize);

    queueSummaryEl.textContent = `${validItems.length} berkas siap diunggah (${formatGeneralDocSize(totalSize)})${savedTotalBytes > 1024 ? ` • Hemat ${formatGeneralDocSize(savedTotalBytes)}` : ''}${uploadQueue.length > validItems.length ? ` • ${uploadQueue.length - validItems.length} ditolak` : ''}`;
    if (btnStartUpload) btnStartUpload.disabled = isUploading || compressingCount > 0 || validItems.length === 0;
    if (btnCompressAll) btnCompressAll.disabled = isUploading || compressingCount > 0 || !validItems.some(q => q.isCompressible && q.status !== 'done');
    if (btnRestoreAll) btnRestoreAll.disabled = isUploading || compressingCount > 0 || !validItems.some(q => q.isCompressed && q.status !== 'done');

    if (uploadQueue.length === 0) {
      queueListEl.innerHTML = `<div style="padding:20px;text-align:center;color:#64748b;background:#f8fafc;border:1px dashed #cbd5e1;border-radius:8px;font-size:13px;">Belum ada berkas di antrean. Klik kotak di atas atau tekan <strong>Tambah Berkas Lagi</strong> untuk memilih banyak dokumen.</div>`;
      return;
    }

    queueListEl.innerHTML = uploadQueue.map(q => {
      const meta = getGeneralDocTypeMeta(q.fileKind, q.file?.name || q.originalFileName || '');
      let statusBadge = '<span class="status-chip status-chip-blue" style="font-size:11px;">Siap</span>';
      if (q.error) statusBadge = `<span class="status-chip status-chip-red" style="font-size:11px;">${escapeHtml(q.error)}</span>`;
      else if (q.compressing) statusBadge = '<span class="status-chip status-chip-amber" style="font-size:11px;">Mengompres...</span>';
      else if (q.status === 'uploading') statusBadge = '<span class="status-chip status-chip-amber" style="font-size:11px;">Mengunggah...</span>';
      else if (q.status === 'done') statusBadge = '<span class="status-chip status-chip-green" style="font-size:11px;">Berhasil</span>';
      else if (q.status === 'failed') statusBadge = `<span class="status-chip status-chip-red" style="font-size:11px;">${escapeHtml(q.uploadErr || 'Gagal')}</span>`;

      const sizeInfoHtml = q.compressing
        ? `<span class="doc-vault-q-chip-progress" data-compress-status-uid="${escapeHtml(q.uid)}">${escapeHtml(q.compressProgressLabel || 'Memproses kompresi...')}</span>`
        : q.isCompressed
        ? `<span class="doc-vault-q-chip-compressed">✓ ${formatGeneralDocSize(q.originalSizeBytes)} &rarr; ${formatGeneralDocSize(q.sizeBytes)} (Hemat ${q.savedPct}%)</span>`
        : `<span>Ukuran: ${formatGeneralDocSize(q.sizeBytes)}${q.preferOriginal ? ' (Asli Dipilih)' : ''}</span>`;

      const rowControlsDisabled = isUploading || q.compressing || q.status === 'done' || Boolean(q.error);
      const compressBarHtml = (q.isCompressible && !q.error && q.status !== 'done')
        ? `
          <div class="doc-vault-q-compress-bar">
            <select class="form-control gd-q-preset-sel doc-vault-q-preset-sel" data-uid="${escapeHtml(q.uid)}" ${rowControlsDisabled ? 'disabled' : ''} aria-label="Pilih target kompresi">
              <option value="auto" ${q.compressPreset === 'auto' ? 'selected' : ''}>Target &lt; 10 MB</option>
              <option value="balanced" ${q.compressPreset === 'balanced' ? 'selected' : ''}>Hemat (~3 MB)</option>
              <option value="compact" ${q.compressPreset === 'compact' ? 'selected' : ''}>Kecil (~1,2 MB)</option>
            </select>
            <button type="button" class="btn btn-sm doc-vault-btn-outline gd-q-compress-btn" data-uid="${escapeHtml(q.uid)}" ${rowControlsDisabled ? 'disabled' : ''}>
              ${uiIcon('sliders', 12)}<span>${q.isCompressed ? 'Kompres Ulang' : 'Kompres Manual'}</span>
            </button>
            ${q.isCompressed ? `
              <button type="button" class="btn btn-sm doc-vault-btn-outline gd-q-restore-btn" data-uid="${escapeHtml(q.uid)}" ${rowControlsDisabled ? 'disabled' : ''}>
                ${uiIcon('refresh', 12)}<span>Pakai Asli</span>
              </button>
            ` : ''}
          </div>
        `
        : '';

      return `
        <div class="doc-vault-queue-row" data-uid="${escapeHtml(q.uid)}">
          ${q.previewUrl ? `<img class="doc-vault-queue-thumb" src="${escapeHtml(q.previewUrl)}" alt="${escapeHtml(q.title)}">` : `<span class="doc-vault-badge ${meta.badgeClass}" style="flex-shrink:0;">${escapeHtml(meta.extLabel)}</span>`}
          <div style="flex:1;min-width:0;display:flex;flex-direction:column;gap:4px;">
            <input type="text" class="form-control gd-q-title-inp" data-uid="${escapeHtml(q.uid)}" value="${escapeHtml(q.title)}" ${q.error || q.status === 'done' || isUploading ? 'disabled' : ''} placeholder="Judul dokumen...">
            <div class="doc-vault-q-rename-line">
              <span class="gd-q-rename-preview" data-uid="${escapeHtml(q.uid)}">${formatQueueRenameCaption(q)}</span>
              <span>•</span>
              ${sizeInfoHtml}
            </div>
            ${compressBarHtml}
          </div>
          <div style="flex-shrink:0;display:flex;align-items:center;gap:6px;">
            ${statusBadge}
            <button type="button" class="btn btn-sm btn-secondary btn-square-sm gd-q-remove" data-uid="${escapeHtml(q.uid)}" ${isUploading || q.compressing ? 'disabled' : ''} aria-label="Hapus dari antrean">${uiIcon('x', 13)}</button>
          </div>
        </div>
      `;
    }).join('');

    queueListEl.querySelectorAll('.gd-q-title-inp').forEach(inp => {
      inp.addEventListener('input', () => {
        const target = uploadQueue.find(q => q.uid === inp.dataset.uid);
        if (!target) return;
        target.title = inp.value;
        const previewEl = queueListEl.querySelector(`.gd-q-rename-preview[data-uid="${CSS.escape(target.uid)}"]`);
        if (previewEl) previewEl.innerHTML = formatQueueRenameCaption(target);
      });
    });
    queueListEl.querySelectorAll('.gd-q-preset-sel').forEach(sel => {
      sel.addEventListener('change', () => {
        const target = uploadQueue.find(q => q.uid === sel.dataset.uid);
        if (target) target.compressPreset = sel.value;
      });
    });
    queueListEl.querySelectorAll('.gd-q-compress-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        const target = uploadQueue.find(q => q.uid === btn.dataset.uid);
        if (target) {
          void compressOneQueueItem(target, target.compressPreset || getGlobalPresetKey(), { forceCompress: true });
        }
      });
    });
    queueListEl.querySelectorAll('.gd-q-restore-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        const target = uploadQueue.find(q => q.uid === btn.dataset.uid);
        if (target) restoreQueueItemOriginal(target);
      });
    });
    queueListEl.querySelectorAll('.gd-q-remove').forEach(btn => {
      btn.onclick = () => {
        const victim = uploadQueue.find(q => q.uid === btn.dataset.uid);
        if (victim?.previewUrl && victim.previewUrl.startsWith('blob:')) {
          try { URL.revokeObjectURL(victim.previewUrl); } catch {}
        }
        uploadQueue = uploadQueue.filter(q => q.uid !== btn.dataset.uid);
        renderUploadQueue();
      };
    });
  };

  const restoreQueueItemOriginal = (q) => {
    if (!q || !q.originalFile || q.compressing || isUploading) return;
    if (q.previewUrl && q.previewUrl.startsWith('blob:') && q.file !== q.originalFile) {
      try { URL.revokeObjectURL(q.previewUrl); } catch {}
      q.previewUrl = '';
      if (q.fileKind === 'image' && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
        try { q.previewUrl = URL.createObjectURL(q.originalFile); } catch {}
      }
    }
    q.file = q.originalFile;
    q.sizeBytes = q.originalSizeBytes || q.originalFile.size || 0;
    q.fileKind = detectGeneralDocFileKind(q.originalFile.name, q.originalFile.type);
    q.isCompressed = false;
    q.preferOriginal = true;
    q.savedPct = 0;
    renderUploadQueue();
  };

  const compressOneQueueItem = async (q, presetKey = 'auto', { forceCompress = false } = {}) => {
    if (!q || !q.isCompressible || q.error || q.status === 'done' || q.compressing) return false;
    const effectivePreset = presetKey === 'none' ? 'auto' : presetKey;
    q.compressPreset = effectivePreset;
    q.compressing = true;
    q.preferOriginal = false;
    q.compressProgressLabel = 'Memulai kompresi...';
    renderUploadQueue();

    try {
      const res = await compressGeneralDocFile(q.originalFile, {
        fileName: q.originalFileName || q.originalFile.name,
        mimeType: q.originalFile.type,
        presetKey: effectivePreset,
        forceCompress,
        onProgress: (p) => {
          const text = p?.label || `Mengompres (${p?.percent || 0}%)...`;
          q.compressProgressLabel = text;
          const statusEl = queueListEl?.querySelector(`[data-compress-status-uid="${CSS.escape(q.uid)}"]`);
          if (statusEl) statusEl.textContent = text;
        }
      });

      if (res.wasCompressed && res.file) {
        if (q.previewUrl && q.previewUrl.startsWith('blob:')) {
          try { URL.revokeObjectURL(q.previewUrl); } catch {}
        }
        if (res.thumbDataUrl) {
          q.previewUrl = res.thumbDataUrl;
        } else if (q.fileKind === 'image' && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
          try { q.previewUrl = URL.createObjectURL(res.file); } catch {}
        }
        q.file = res.file;
        q.sizeBytes = res.compressedSizeBytes;
        q.isCompressed = true;
        q.savedPct = res.savedPct;
      } else {
        q.file = q.originalFile;
        q.sizeBytes = q.originalSizeBytes;
        q.isCompressed = false;
        q.savedPct = 0;
        if (forceCompress) {
          showToast(`"${q.originalFileName}" sudah optimal — ukuran asli dipertahankan.`, 'info');
        }
      }
      return res.wasCompressed;
    } catch (err) {
      if (forceCompress) {
        showToast(`Kompresi "${q.originalFileName}" gagal: ${err?.message || 'Error'}`, 'warning');
      }
      return false;
    } finally {
      q.compressing = false;
      q.compressProgressLabel = '';
      renderUploadQueue();
    }
  };

  const shouldAutoCompressItem = (q, presetKey) => {
    if (!q || !q.isCompressible || q.isCompressed || q.preferOriginal || q.error || q.status === 'done') return false;
    if (presetKey === 'none') return false;
    const preset = COMPRESSION_PRESETS[presetKey] || COMPRESSION_PRESETS.auto;
    const origSize = Number(q.originalSizeBytes || q.sizeBytes || 0);
    if (origSize > preset.targetBytes) return true;
    if (q.fileKind === 'image' && origSize > GENERAL_DOC_AUTO_COMPRESS_THRESHOLD_BYTES) return true;
    return false;
  };

  const runAutoCompressForQueueItems = async (items = []) => {
    if (!autoCompressChk?.checked) return;
    const presetKey = getGlobalPresetKey();
    if (presetKey === 'none') return;
    for (const q of items) {
      if (!uploadQueue.includes(q)) continue;
      if (shouldAutoCompressItem(q, presetKey)) {
        await compressOneQueueItem(q, presetKey, { forceCompress: false });
      }
    }
  };

  autoRenameChk?.addEventListener('change', () => renderUploadQueue());
  autoCompressChk?.addEventListener('change', () => {
    if (autoCompressChk.checked) {
      if (compressPresetSel && compressPresetSel.value === 'none') {
        compressPresetSel.value = 'auto';
      }
      void runAutoCompressForQueueItems(uploadQueue);
    }
  });
  compressPresetSel?.addEventListener('change', () => {
    const val = getGlobalPresetKey();
    if (val === 'none') {
      if (autoCompressChk) autoCompressChk.checked = false;
      return;
    }
    for (const q of uploadQueue) {
      if (!q.isCompressed && q.status !== 'done') q.compressPreset = val;
    }
    renderUploadQueue();
    if (autoCompressChk?.checked) {
      void runAutoCompressForQueueItems(uploadQueue);
    }
  });
  btnCompressAll?.addEventListener('click', async () => {
    if (isUploading) return;
    const presetKey = getGlobalPresetKey() === 'none' ? 'auto' : getGlobalPresetKey();
    if (compressPresetSel && compressPresetSel.value === 'none') compressPresetSel.value = presetKey;
    const targets = uploadQueue.filter(q => q.isCompressible && !q.error && q.status !== 'done');
    for (const q of targets) {
      if (!uploadQueue.includes(q)) continue;
      await compressOneQueueItem(q, presetKey, { forceCompress: true });
    }
  });
  btnRestoreAll?.addEventListener('click', () => {
    if (isUploading) return;
    for (const q of uploadQueue) {
      if (q.isCompressed && q.status !== 'done') restoreQueueItemOriginal(q);
    }
  });

  const enqueueFilesAndOpenModal = (fileList, { prefillFolder = '' } = {}) => {
    const files = [...(fileList || [])];
    if (files.length === 0) return;
    const folderInputEl = container.querySelector('#gd-up-folder');
    if (folderInputEl && !folderInputEl.value.trim()) {
      const fallbackFld = prefillFolder || (docFolderFilter !== 'all' && docFolderFilter !== '__none__' ? docFolderFilter : '');
      if (fallbackFld) folderInputEl.value = fallbackFld;
    }
    const allQueuedOrAdded = [
      ...uploadQueue.map(q => q.originalFile || q.file).filter(Boolean),
      ...files
    ];
    applyAutoOrganizeForFiles(allQueuedOrAdded, { prefillFolder });
    const defaultPreset = getGlobalPresetKey() === 'none' ? 'auto' : getGlobalPresetKey();
    const addedItems = [];
    for (const f of files) {
      const kind = detectGeneralDocFileKind(f.name, f.type);
      let err = '';
      if (kind === 'blocked') err = 'Format eksekusi diblokir demi keamanan';
      let previewUrl = '';
      if (kind === 'image' && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
        try { previewUrl = URL.createObjectURL(f); } catch {}
      }
      const isZip = isZipFileName(f.name, f.type);
      const isCompressible = !err && isCompressibleGeneralDoc(f.name, f.type, kind);
      const item = {
        uid: `q-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        originalFile: f,
        file: f,
        originalFileName: f.name,
        originalSizeBytes: f.size || 0,
        title: f._customTitle || deriveGeneralDocTitle(f.name),
        fileKind: kind,
        sizeBytes: f.size || 0,
        isCompressible,
        isZip,
        isCompressed: false,
        preferOriginal: false,
        compressPreset: defaultPreset,
        compressing: false,
        compressProgressLabel: '',
        savedPct: 0,
        previewUrl,
        error: err,
        status: err ? 'invalid' : 'ready',
        uploadErr: ''
      };
      uploadQueue.push(item);
      addedItems.push(item);
    }
    progWrapEl?.classList.add('hidden');
    uploadModal?.classList.remove('hidden');
    renderUploadQueue();
    if (addedItems.some(x => x.isCompressible)) {
      void runAutoCompressForQueueItems(addedItems);
    }
  };

  const handleCameraCapturedFiles = async (fileList) => {
    const rawFiles = [...(fileList || [])];
    if (rawFiles.length === 0) return;
    const processedFiles = [];
    const now = new Date();
    const stampLabel = now.toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' });
    const timeLabel = now.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }).replace(':', '.');

    for (let idx = 0; idx < rawFiles.length; idx++) {
      const targetFile = rawFiles[idx];
      const rawName = String(targetFile?.name || '').trim();
      const looksGeneric = !rawName || /^(?:image|photo|img|cam|dsc|pxl|\d{6,})[._-]?\d*\./i.test(rawName);
      if (looksGeneric) {
        targetFile._customTitle = `Foto Dokumentasi ${stampLabel} ${timeLabel}${rawFiles.length > 1 ? ` (${idx + 1})` : ''}`;
      }
      processedFiles.push(targetFile);
    }

    const activeFld = docFolderFilter !== 'all' && docFolderFilter !== '__none__' ? docFolderFilter : 'Gambar_Foto';
    enqueueFilesAndOpenModal(processedFiles, { prefillFolder: activeFld });
  };

  const scrollPageEl = container.querySelector('#gd-scroll-page');
  const pageDropOverlay = container.querySelector('#gd-page-drop-overlay');
  const quickFileInp = container.querySelector('#gd-quick-file-input');
  const modalDropzone = container.querySelector('#gd-modal-dropzone');
  const modalFileInp = container.querySelector('#gd-modal-file-input');
  const cameraCaptureInp = container.querySelector('#gd-camera-capture-input');
  let dragDepth = 0;

  scrollPageEl?.addEventListener('dragenter', (e) => {
    if (!e.dataTransfer?.types?.includes('Files')) return;
    e.preventDefault();
    dragDepth += 1;
    pageDropOverlay?.classList.remove('hidden');
  });
  scrollPageEl?.addEventListener('dragover', (e) => {
    if (!e.dataTransfer?.types?.includes('Files')) return;
    e.preventDefault();
  });
  scrollPageEl?.addEventListener('dragleave', (e) => {
    if (!e.dataTransfer?.types?.includes('Files')) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) pageDropOverlay?.classList.add('hidden');
  });
  scrollPageEl?.addEventListener('drop', (e) => {
    e.preventDefault();
    dragDepth = 0;
    pageDropOverlay?.classList.add('hidden');
    if (e.dataTransfer?.files?.length) enqueueFilesAndOpenModal(e.dataTransfer.files);
  });

  modalDropzone?.addEventListener('click', () => modalFileInp?.click());
  modalDropzone?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      modalFileInp?.click();
    }
  });
  modalDropzone?.addEventListener('dragover', (e) => {
    e.preventDefault();
    modalDropzone.classList.add('is-dragover');
  });
  modalDropzone?.addEventListener('dragleave', () => modalDropzone.classList.remove('is-dragover'));
  modalDropzone?.addEventListener('drop', (e) => {
    e.preventDefault();
    modalDropzone.classList.remove('is-dragover');
    if (e.dataTransfer?.files?.length) enqueueFilesAndOpenModal(e.dataTransfer.files);
  });

  quickFileInp?.addEventListener('change', (e) => {
    if (e.target.files?.length) enqueueFilesAndOpenModal(e.target.files);
    e.target.value = '';
  });
  modalFileInp?.addEventListener('change', (e) => {
    if (e.target.files?.length) enqueueFilesAndOpenModal(e.target.files);
    e.target.value = '';
  });
  cameraCaptureInp?.addEventListener('change', (e) => {
    if (e.target.files?.length) handleCameraCapturedFiles(e.target.files);
    e.target.value = '';
  });

  const openCameraCapture = () => cameraCaptureInp?.click();
  container.querySelector('#btn-gd-camera-capture')?.addEventListener('click', openCameraCapture);
  container.querySelector('#btn-gd-mobile-camera')?.addEventListener('click', openCameraCapture);
  container.querySelector('#btn-gd-modal-camera')?.addEventListener('click', openCameraCapture);

  const openBlankUploadModal = (prefillFolder = '') => {
    const folderInputEl = container.querySelector('#gd-up-folder');
    const targetFld = prefillFolder || (docFolderFilter !== 'all' && docFolderFilter !== '__none__' ? docFolderFilter : '');
    if (folderInputEl && targetFld) folderInputEl.value = targetFld;
    progWrapEl?.classList.add('hidden');
    uploadModal?.classList.remove('hidden');
    renderUploadQueue();
  };
  container.querySelector('#btn-gd-open-upload')?.addEventListener('click', () => openBlankUploadModal());
  container.querySelector('#btn-gd-mobile-upload')?.addEventListener('click', () => openBlankUploadModal());
  container.querySelector('#btn-gd-empty-upload')?.addEventListener('click', () => openBlankUploadModal());
  container.querySelector('#btn-gd-upload-to-folder')?.addEventListener('click', () => openBlankUploadModal(docFolderFilter));
  container.querySelector('#btn-gd-add-more-files')?.addEventListener('click', () => modalFileInp?.click());
  const modalFolderInp = container.querySelector('#gd-modal-folder-input');
  container.querySelector('#btn-gd-pick-local-folder')?.addEventListener('click', () => modalFolderInp?.click());
  modalFolderInp?.addEventListener('change', (e) => {
    const files = [...(e.target.files || [])];
    if (files.length === 0) return;
    const firstRel = String(files[0]?.webkitRelativePath || '').replace(/\\/g, '/');
    const localFldName = firstRel.includes('/') ? sanitizeDriveCompatibleFolderName(firstRel.split('/')[0], '') : '';
    const folderInputEl = container.querySelector('#gd-up-folder');
    if (folderInputEl && localFldName && !folderInputEl.value.trim()) {
      folderInputEl.value = localFldName;
    }
    enqueueFilesAndOpenModal(files);
    e.target.value = '';
  });
  container.querySelector('#btn-gd-clear-queue')?.addEventListener('click', () => {
    if (isUploading || uploadQueue.some(q => q.compressing)) return;
    for (const q of uploadQueue) {
      if (q.previewUrl && q.previewUrl.startsWith('blob:')) {
        try { URL.revokeObjectURL(q.previewUrl); } catch {}
      }
    }
    uploadQueue = [];
    userEditedCategory = false;
    userEditedFolder = false;
    if (autoOrganizeNoteEl) autoOrganizeNoteEl.textContent = '';
    if (folderInputMainEl) folderInputMainEl.value = '';
    renderUploadQueue();
  });

  const closeUploadModal = () => {
    if (isUploading) return;
    uploadModal?.classList.add('hidden');
  };
  container.querySelector('#btn-close-gd-upload')?.addEventListener('click', closeUploadModal);
  container.querySelector('#btn-gd-cancel-upload')?.addEventListener('click', closeUploadModal);

  btnStartUpload?.addEventListener('click', async () => {
    if (isUploading) return;
    if (uploadQueue.some(q => q.compressing)) {
      showToast('Mohon tunggu proses kompresi berkas selesai...', 'info');
      return;
    }
    const readyItems = uploadQueue.filter(q => !q.error && q.status !== 'done');
    if (readyItems.length === 0) return;

    const kategori = container.querySelector('#gd-up-category')?.value || 'Umum / Lainnya';
    const baseFolder = String(container.querySelector('#gd-up-folder')?.value || '').trim();
    const autoGroupByType = Boolean(container.querySelector('#gd-up-auto-group-type')?.checked);
    const autoCompressOn = Boolean(autoCompressChk?.checked);
    const globalPresetKey = getGlobalPresetKey();
    const autoRenameOn = Boolean(autoRenameChk?.checked);
    const year = String(container.querySelector('#gd-up-year')?.value || new Date().getFullYear()).trim() || String(new Date().getFullYear());
    const tags = normalizeGeneralDocTags(container.querySelector('#gd-up-tags')?.value || '');
    const hasCloud = Boolean(getStoredAuthToken());

    isUploading = true;
    progWrapEl?.classList.remove('hidden');
    renderUploadQueue();

    let okCount = 0;
    let failCount = 0;
    let cloudOnlyCount = 0;
    const total = readyItems.length;

    for (let i = 0; i < readyItems.length; i++) {
      const q = readyItems[i];
      q.status = 'uploading';
      const basePct = Math.round((i / total) * 100);
      if (progLabelEl) progLabelEl.textContent = `Menyiapkan (${i + 1}/${total}): ${q.file.name}`;
      if (progPctEl) progPctEl.textContent = `${basePct}%`;
      if (progBarEl) progBarEl.style.width = `${basePct}%`;
      renderUploadQueue();

      try {
        if (autoCompressOn && shouldAutoCompressItem(q, globalPresetKey)) {
          await compressOneQueueItem(q, globalPresetKey, { forceCompress: false });
          q.status = 'uploading';
        }

        const renameResult = autoRenameGeneralDocFile(q.file.name, {
          mimeType: q.file.type,
          fileKind: q.fileKind,
          title: q.title,
          enabled: autoRenameOn
        });
        const prepared = await readGeneralDocFileToBase64(q.file);
        prepared.fileName = renameResult.fileName;

        const effectiveFolder = buildAutoGroupedDriveFolderName({
          folder: baseFolder,
          typeGroup: prepared.typeGroup,
          autoGroupByType
        });
        const codeInfo = store.getNextGeneralDocCodeInfo(new Date());
        const docId = `doc-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
        let thumbDataUrl = '';
        if (prepared.fileKind === 'image') {
          thumbDataUrl = await createImageThumbDataUrlFromBase64(prepared.fileBase64, prepared.mimeType);
          if (thumbDataUrl) rememberLocalImageThumb(docId, thumbDataUrl);
        }
        const draftEntry = {
          id: docId,
          unitId: store.getActiveUnitId(),
          sequenceNumber: codeInfo.sequenceNumber,
          year,
          kodeDokumen: codeInfo.kodeDokumen,
          judul: String(q.title || '').trim() || deriveGeneralDocTitle(q.originalFileName || q.file.name),
          kategori,
          folder: effectiveFolder,
          tags,
          catatan: q.isCompressed ? `Dikompres: ${formatGeneralDocSize(q.originalSizeBytes)} -> ${formatGeneralDocSize(prepared.fileSizeBytes)}` : '',
          fileKind: prepared.fileKind,
          typeGroup: prepared.typeGroup,
          fileName: prepared.fileName,
          mimeType: prepared.mimeType,
          fileSizeBytes: prepared.fileSizeBytes,
          ...(thumbDataUrl ? { thumbDataUrl } : {}),
          hasCloudFile: true,
          driveSynced: false,
          uploadedAt: new Date().toISOString()
        };

        if (progLabelEl) progLabelEl.textContent = `Mengunggah (${i + 1}/${total}): ${prepared.fileName}`;

        if (hasCloud) {
          const cloudRes = await recordGeneralDocCloud({
            entry: draftEntry,
            fileBase64: prepared.fileBase64
          }, {
            onProgress: (p) => {
              const subPct = Math.round(((i + (Number(p?.percent || 0) / 100)) / total) * 100);
              if (progLabelEl && p?.label) progLabelEl.textContent = `(${i + 1}/${total}) ${p.label}`;
              if (progPctEl) progPctEl.textContent = `${subPct}%`;
              if (progBarEl) progBarEl.style.width = `${subPct}%`;
            }
          });
          if (!cloudRes?.ok) {
            throw new Error(cloudRes?.error || 'Gagal menyimpan ke server cloud.');
          }
          const savedItem = cloudRes.item || draftEntry;
          if (!savedItem.driveSynced) cloudOnlyCount += 1;
          if (thumbDataUrl) {
            rememberLocalImageThumb(savedItem.id, thumbDataUrl);
          } else if (prepared.fileKind === 'image' && prepared.fileBase64 && prepared.fileSizeBytes <= 4 * 1024 * 1024) {
            rememberLocalImageThumb(savedItem.id, `data:${prepared.mimeType};base64,${prepared.fileBase64}`);
          }
          if (effectiveFolder) {
            store.upsertGeneralDocFolderLocal({
              name: effectiveFolder,
              group: prepared.typeGroup,
              kategori,
              driveFolderUrl: cloudRes.driveSync?.folderUrl || savedItem.driveFolderUrl || ''
            });
          }
          if (prepared.fileSizeBytes <= 4 * 1024 * 1024) {
            store.saveGeneralDocFileLocal(savedItem.id, {
              id: savedItem.id,
              fileName: prepared.fileName,
              mimeType: prepared.mimeType,
              fileKind: prepared.fileKind,
              fileBase64: prepared.fileBase64
            });
          }
          if (Array.isArray(cloudRes.generalDocuments)) {
            store.setState({ generalDocuments: cloudRes.generalDocuments }, false);
            store.saveGeneralDocuments(cloudRes.generalDocuments);
          } else {
            store.upsertGeneralDocLocal(savedItem);
          }
          if (cloudRes.syncRev) setLastKnownSyncRev(cloudRes.syncRev);
        } else {
          store.saveGeneralDocFileLocal(docId, {
            id: docId,
            fileName: prepared.fileName,
            mimeType: prepared.mimeType,
            fileKind: prepared.fileKind,
            fileBase64: prepared.fileBase64
          });
          if (prepared.fileKind === 'image' && prepared.fileBase64) {
            rememberLocalImageThumb(docId, `data:${prepared.mimeType};base64,${prepared.fileBase64}`);
          }
          store.upsertGeneralDocLocal(draftEntry);
          if (effectiveFolder) {
            store.upsertGeneralDocFolderLocal({
              name: effectiveFolder,
              group: prepared.typeGroup,
              kategori
            });
          }
        }

        q.status = 'done';
        okCount += 1;
      } catch (err) {
        q.status = 'failed';
        q.uploadErr = err?.message || 'Gagal unggah';
        failCount += 1;
      }
      if (progPctEl) progPctEl.textContent = `${Math.round(((i + 1) / total) * 100)}%`;
      if (progBarEl) progBarEl.style.width = `${Math.round(((i + 1) / total) * 100)}%`;
      renderUploadQueue();
    }

    isUploading = false;
    if (failCount === 0) {
      for (const q of uploadQueue) {
        if (q.previewUrl && q.previewUrl.startsWith('blob:')) {
          try { URL.revokeObjectURL(q.previewUrl); } catch {}
        }
      }
      uploadQueue = [];
      uploadModal?.classList.add('hidden');
      renderGeneralDocsView(container);
      if (cloudOnlyCount > 0) {
        showToast(`${okCount} dokumen tersimpan di Server Cloud (${cloudOnlyCount} belum tersinkron Drive karena ukuran besar/limit Drive).`, 'info');
      } else {
        showToast(`${okCount} dokumen berhasil diunggah ke Gudang Dokumen.`, 'success');
      }
    } else {
      renderUploadQueue();
      showToast(`Unggah selesai: ${okCount} berhasil, ${failCount} gagal. Periksa pesan pada baris merah.`, 'warning');
    }
  });

  // =========================================================================
  // MODAL PRATINJAU (PDF, WORD, EXCEL, PPTX, GAMBAR, TEKS, ARSIP LAIN)
  // =========================================================================
  const prevModal = container.querySelector('#modal-doc-vault-preview');
  const prevTitle = container.querySelector('#modal-gd-prev-title');
  const prevSub = container.querySelector('#modal-gd-prev-sub');
  const prevBody = container.querySelector('#modal-gd-prev-body');
  const prevStatus = container.querySelector('#modal-gd-prev-status');
  const btnPrevDriveLink = container.querySelector('#btn-gd-prev-open-drive');
  const btnPrevDownload = container.querySelector('#btn-gd-prev-download');

  let activeObjectUrl = '';
  const cleanupObjUrl = () => {
    if (activeObjectUrl) {
      try { URL.revokeObjectURL(activeObjectUrl); } catch {}
      activeObjectUrl = '';
    }
  };
  const closePrevModal = () => {
    cleanupObjUrl();
    if (prevBody) prevBody.innerHTML = '';
    prevModal?.classList.add('hidden');
  };
  container.querySelector('#btn-close-gd-prev')?.addEventListener('click', closePrevModal);

  container.querySelectorAll('.gd-act-preview').forEach(btn => {
    btn.addEventListener('click', async () => {
      const item = allDocs.find(d => d.id === btn.dataset.id);
      if (!item || !prevModal || !prevBody) return;
      cleanupObjUrl();

      if (prevTitle) prevTitle.textContent = `${item.kodeDokumen || ''} — ${item.judul}`;
      if (prevSub) {
        prevSub.textContent = `${item.kategori || 'Umum'}${item.folder ? ` • Folder: ${item.folder}` : ''} • ${formatGeneralDocSize(item.fileSizeBytes)} • ${item.fileName}`;
      }
      prevBody.innerHTML = `<div style="color:#334155;font-size:13px;display:inline-flex;align-items:center;gap:8px;background:#fff;padding:14px 20px;border-radius:8px;">${uiIcon('loader', 15, 'spin-icon')}<span>Memuat berkas pratinjau...</span></div>`;

      if (item.driveSynced && item.driveUrl) {
        if (prevStatus) prevStatus.innerHTML = `<span class="status-chip status-chip-green">${uiIcon('cloudCheck', 12)}<span>Tersimpan di Google Drive</span></span>`;
        if (btnPrevDriveLink) {
          btnPrevDriveLink.href = item.driveUrl;
          btnPrevDriveLink.classList.remove('hidden');
        }
      } else {
        if (prevStatus) prevStatus.innerHTML = `<span class="status-chip status-chip-amber">${uiIcon('cloud', 12)}<span>Tersimpan di Cloud Lokal</span></span>`;
        btnPrevDriveLink?.classList.add('hidden');
      }

      prevModal.classList.remove('hidden');

      const fileRec = await resolveGeneralDocBinary(item);
      if (!fileRec?.fileBase64) {
        if (btnPrevDownload) {
          btnPrevDownload.disabled = !item.driveDownloadUrl;
          btnPrevDownload.onclick = () => { if (item.driveDownloadUrl) window.open(item.driveDownloadUrl, '_blank', 'noopener'); };
        }
        if (item.driveFileId) {
          prevBody.innerHTML = `<iframe src="https://drive.google.com/file/d/${encodeURIComponent(item.driveFileId)}/preview" title="Pratinjau Google Drive" style="width:100%;height:100%;min-height:460px;border:1px solid #cbd5e1;border-radius:6px;background:#fff;"></iframe>`;
        } else {
          prevBody.innerHTML = `<div style="background:#fff;padding:24px;border-radius:8px;text-align:center;color:#475569;font-size:13px;">Berkas biner tidak tersedia lokal. Gunakan tombol <strong>Buka di Google Drive</strong> bila sudah tersinkron.</div>`;
        }
        return;
      }

      if (btnPrevDownload) {
        btnPrevDownload.disabled = false;
        btnPrevDownload.onclick = () => triggerDownloadFromRec(fileRec, item.fileName);
      }

      const bytes = base64ToUint8Array(fileRec.fileBase64);
      const mime = fileRec.mimeType || getGeneralDocMimeFromName(item.fileName);
      const blob = new Blob([bytes], { type: mime });
      const kind = detectGeneralDocFileKind(item.fileName, mime);
      const lowerName = String(item.fileName || '').toLowerCase();

      if (kind === 'pdf') {
        activeObjectUrl = URL.createObjectURL(blob);
        prevBody.innerHTML = `<iframe src="${activeObjectUrl}" title="Pratinjau PDF" style="width:100%;height:100%;min-height:460px;border:1px solid #cbd5e1;border-radius:6px;background:#ffffff;"></iframe>`;
        return;
      }

      if (kind === 'word') {
        if (!lowerName.endsWith('.doc') && !lowerName.endsWith('.odt') && !lowerName.endsWith('.rtf') && typeof window?.docx?.renderAsync === 'function') {
          prevBody.innerHTML = '<div id="gd-docx-preview-host" class="doc-vault-docx-host"></div>';
          const host = prevBody.querySelector('#gd-docx-preview-host');
          try {
            await window.docx.renderAsync(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength), host);
            return;
          } catch (err) {
            console.warn('[generalDocs] docx-preview fallback:', err);
          }
        }
        prevBody.innerHTML = `
          <div style="background:#fff;padding:28px;border-radius:10px;text-align:center;max-width:480px;box-shadow:0 4px 16px rgba(15,23,42,0.08);">
            <div style="margin-bottom:10px;"><span class="doc-vault-badge is-word" style="font-size:13px;padding:4px 12px;">Dokumen Word</span></div>
            <div style="font-weight:700;color:#0f172a;font-size:15px;margin-bottom:6px;overflow-wrap:anywhere;">${escapeHtml(item.fileName)}</div>
            <p style="font-size:13px;color:#475569;margin:0 0 14px 0;">Pratinjau langsung mendukung <code>.docx</code> modern atau lewat Google Drive. Unduh berkas untuk membukanya penuh di Microsoft Word.</p>
            <button type="button" id="btn-gd-inline-dl" class="btn btn-sm doc-vault-btn-navy">${uiIcon('download', 13)}<span>Unduh Berkas Word</span></button>
          </div>
        `;
        prevBody.querySelector('#btn-gd-inline-dl')?.addEventListener('click', () => triggerDownloadFromRec(fileRec, item.fileName));
        return;
      }

      if (kind === 'excel') {
        if (lowerName.endsWith('.xls') || lowerName.endsWith('.ods')) {
          prevBody.innerHTML = `
            <div style="background:#fff;padding:28px;border-radius:10px;text-align:center;max-width:480px;box-shadow:0 4px 16px rgba(15,23,42,0.08);">
              <div style="margin-bottom:10px;"><span class="doc-vault-badge is-excel" style="font-size:13px;padding:4px 12px;">Spreadsheet</span></div>
              <div style="font-weight:700;color:#0f172a;font-size:15px;margin-bottom:6px;overflow-wrap:anywhere;">${escapeHtml(item.fileName)}</div>
              <p style="font-size:13px;color:#475569;margin:0 0 14px 0;">Pratinjau tabel otomatis mendukung <code>.xlsx</code> &amp; <code>.csv</code>. Untuk format <code>.xls</code>/<code>.ods</code>, silakan unduh berkas atau buka lewat Google Drive.</p>
              <button type="button" id="btn-gd-inline-dl-xls" class="btn btn-sm doc-vault-btn-navy">${uiIcon('download', 13)}<span>Unduh Berkas Excel</span></button>
            </div>
          `;
          prevBody.querySelector('#btn-gd-inline-dl-xls')?.addEventListener('click', () => triggerDownloadFromRec(fileRec, item.fileName));
          return;
        }
        try {
          const parsed = await parseSpreadsheetInput(blob, item.fileName);
          const sheets = Array.isArray(parsed?.sheets) ? parsed.sheets : [];
          if (sheets.length === 0) throw new Error('Sheet kosong');
          let currentSheetIdx = 0;

          const renderSheetPreview = (idx) => {
            const sheet = sheets[idx] || sheets[0];
            const grid = Array.isArray(sheet.grid) ? sheet.grid : [];
            const maxRows = 300;
            const rowsSlice = grid.slice(0, maxRows);
            const maxCols = rowsSlice.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 0);

            prevBody.innerHTML = `
              <div class="doc-vault-xlsx-wrap">
                <div class="doc-vault-xlsx-bar">
                  <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">
                    ${sheets.map((s, si) => `<button type="button" class="doc-vault-sheet-tab ${si === idx ? 'is-active' : ''}" data-si="${si}">${escapeHtml(s.name || `Sheet ${si + 1}`)}</button>`).join('')}
                  </div>
                  <span style="font-size:12px;color:#475569;">${grid.length} baris × ${maxCols} kolom${grid.length > maxRows ? ` (menampilkan ${maxRows} baris pertama)` : ''}</span>
                </div>
                <div class="doc-vault-xlsx-scroll">
                  <table class="doc-vault-xlsx-table">
                    <tbody>
                      ${rowsSlice.length === 0 ? '<tr><td style="padding:18px;color:#64748b;">Sheet kosong</td></tr>' : rowsSlice.map((row, ri) => `
                        <tr class="${ri === (sheet.headerRowIndex || 0) ? 'is-header-row' : ''}">
                          <td class="doc-vault-xlsx-rownum">${ri + 1}</td>
                          ${Array.from({ length: maxCols }, (_, ci) => `<td>${escapeHtml(String(row?.[ci] ?? ''))}</td>`).join('')}
                        </tr>
                      `).join('')}
                    </tbody>
                  </table>
                </div>
              </div>
            `;
            prevBody.querySelectorAll('[data-si]').forEach(tBtn => {
              tBtn.onclick = () => {
                currentSheetIdx = Number(tBtn.dataset.si) || 0;
                renderSheetPreview(currentSheetIdx);
              };
            });
          };

          renderSheetPreview(0);
          return;
        } catch (err) {
          prevBody.innerHTML = `
            <div style="background:#fff;padding:24px;border-radius:8px;text-align:center;color:#475569;font-size:13px;">
              Gagal merender pratinjau tabel Excel (${escapeHtml(err.message)}). Gunakan tombol <strong>Unduh Berkas</strong> di bawah.
            </div>
          `;
        }
        return;
      }

      if (kind === 'ppt') {
        if (!lowerName.endsWith('.ppt') && !lowerName.endsWith('.odp')) {
          const slides = await extractPptxSlidesPreview(bytes);
          if (slides.length > 0) {
            prevBody.innerHTML = `
              <div class="doc-vault-ppt-deck">
                <div style="font-size:12px;font-weight:700;color:#475569;margin-bottom:4px;">Pratinjau Teks Slide Presentasi (${slides.length} slide)</div>
                ${slides.map(sl => `
                  <div class="doc-vault-ppt-slide">
                    <div class="doc-vault-ppt-slide-head">Slide ${sl.num}</div>
                    <div class="doc-vault-ppt-slide-body">
                      ${sl.lines.length > 0 ? sl.lines.map(l => `<p style="margin:0 0 6px 0;">${escapeHtml(l)}</p>`).join('') : '<em style="color:#94a3b8;">(Slide hanya berisi gambar/grafik atau kosong)</em>'}
                    </div>
                  </div>
                `).join('')}
              </div>
            `;
            return;
          }
        }
        prevBody.innerHTML = `
          <div style="background:#fff;padding:28px;border-radius:10px;text-align:center;max-width:480px;box-shadow:0 4px 16px rgba(15,23,42,0.08);">
            <div style="margin-bottom:10px;"><span class="doc-vault-badge is-ppt" style="font-size:13px;padding:4px 12px;">PowerPoint (${escapeHtml(lowerName.endsWith('.ppt') ? 'PPT' : lowerName.endsWith('.odp') ? 'ODP' : 'PPTX')})</span></div>
            <div style="font-weight:700;color:#0f172a;font-size:15px;margin-bottom:6px;overflow-wrap:anywhere;">${escapeHtml(item.fileName)}</div>
            <p style="font-size:13px;color:#475569;margin:0 0 14px 0;">Unduh berkas presentasi atau buka di Google Drive untuk tampilan slide lengkap dengan gambar &amp; animasi.</p>
            <button type="button" id="btn-gd-inline-dl-ppt" class="btn btn-sm doc-vault-btn-navy">${uiIcon('download', 13)}<span>Unduh PowerPoint</span></button>
          </div>
        `;
        prevBody.querySelector('#btn-gd-inline-dl-ppt')?.addEventListener('click', () => triggerDownloadFromRec(fileRec, item.fileName));
        return;
      }

      if (kind === 'image') {
        activeObjectUrl = URL.createObjectURL(blob);
        prevBody.innerHTML = `<img src="${activeObjectUrl}" alt="${escapeHtml(item.judul)}" style="max-width:100%;max-height:100%;object-fit:contain;border-radius:6px;box-shadow:0 4px 16px rgba(15,23,42,0.14);background:#ffffff;" />`;
        return;
      }

      if (/\.(mp4|webm|mov|mkv|avi)$/i.test(lowerName) || mime.startsWith('video/')) {
        activeObjectUrl = URL.createObjectURL(blob);
        prevBody.innerHTML = `
          <div class="doc-vault-media-player-card">
            <video controls style="width:100%;max-height:62vh;border-radius:8px;background:#0f172a;" src="${activeObjectUrl}"></video>
            <div style="font-size:12.5px;color:#475569;">${escapeHtml(item.fileName)} (${formatGeneralDocSize(item.fileSizeBytes)})</div>
          </div>
        `;
        return;
      }

      if (/\.(mp3|wav|ogg|m4a)$/i.test(lowerName) || mime.startsWith('audio/')) {
        activeObjectUrl = URL.createObjectURL(blob);
        prevBody.innerHTML = `
          <div class="doc-vault-media-player-card">
            <div style="font-weight:700;color:#0f172a;font-size:15px;">${uiIcon('music', 18)} ${escapeHtml(item.judul || item.fileName)}</div>
            <audio controls style="width:100%;max-width:520px;" src="${activeObjectUrl}"></audio>
            <div style="font-size:12px;color:#64748b;">${escapeHtml(item.fileName)} (${formatGeneralDocSize(item.fileSizeBytes)})</div>
          </div>
        `;
        return;
      }

      const isTextPreviewable = /\.(txt|md|json|xml|log|yaml|yml|ini)$/i.test(lowerName) || mime.startsWith('text/') || mime === 'application/json';
      if (isTextPreviewable) {
        const decoder = new TextDecoder('utf-8');
        const textSample = decoder.decode(bytes.slice(0, 200 * 1024));
        prevBody.innerHTML = `<pre class="doc-vault-text-preview">${escapeHtml(textSample)}${bytes.byteLength > 200 * 1024 ? '\n\n... (dipotong pada 200 KB pertama untuk pratinjau cepat) ...' : ''}</pre>`;
        return;
      }

      const typeMeta = getGeneralDocTypeMeta(kind, item.fileName);
      prevBody.innerHTML = `
        <div style="background:#fff;padding:28px;border-radius:10px;text-align:center;max-width:480px;box-shadow:0 4px 16px rgba(15,23,42,0.08);">
          <div style="margin-bottom:10px;"><span class="doc-vault-badge ${typeMeta.badgeClass}" style="font-size:13px;padding:4px 12px;">${escapeHtml(typeMeta.extLabel)}</span></div>
          <div style="font-weight:700;color:#0f172a;font-size:15px;margin-bottom:6px;overflow-wrap:anywhere;">${escapeHtml(item.fileName)}</div>
          <div style="font-size:12.5px;color:#64748b;margin-bottom:14px;">Ukuran: ${formatGeneralDocSize(item.fileSizeBytes)}</div>
          <p style="font-size:13px;color:#475569;margin:0 0 14px 0;">Pratinjau langsung tidak tersedia untuk format ini. Klik tombol di bawah untuk mengunduh berkas asli atau membukanya melalui Google Drive.</p>
          <button type="button" id="btn-gd-inline-dl-other" class="btn btn-sm doc-vault-btn-navy">${uiIcon('download', 13)}<span>Unduh Berkas</span></button>
        </div>
      `;
      prevBody.querySelector('#btn-gd-inline-dl-other')?.addEventListener('click', () => triggerDownloadFromRec(fileRec, item.fileName));
    });
  });

  // Single Download
  container.querySelectorAll('.gd-act-download').forEach(btn => {
    btn.addEventListener('click', async () => {
      const item = allDocs.find(d => d.id === btn.dataset.id);
      if (!item) return;
      showToast(`Menyiapkan unduhan "${item.fileName}"...`, 'info');
      const rec = await resolveGeneralDocBinary(item);
      if (rec && triggerDownloadFromRec(rec, item.fileName)) {
        return;
      }
      if (item.driveDownloadUrl) {
        window.open(item.driveDownloadUrl, '_blank', 'noopener');
      } else {
        showToast('Berkas biner tidak ditemukan untuk diunduh.', 'error');
      }
    });
  });

  // Single Drive Sync
  container.querySelectorAll('.gd-act-drive').forEach(btn => {
    btn.addEventListener('click', async () => {
      const item = allDocs.find(d => d.id === btn.dataset.id);
      if (!item || !getStoredAuthToken()) {
        showToast('Login cloud diperlukan untuk mengirim arsip ke Google Drive.', 'warning');
        return;
      }
      btn.disabled = true;
      try {
        const localFile = await store.getGeneralDocFileLocal(item.id);
        const res = await syncGeneralDocDriveCloud(item.id, localFile?.fileBase64 || '');
        if (res?.ok) {
          if (Array.isArray(res.generalDocuments)) {
            store.setState({ generalDocuments: res.generalDocuments }, false);
            store.saveGeneralDocuments(res.generalDocuments);
          } else if (res.item) {
            store.upsertGeneralDocLocal(res.item);
          }
          renderGeneralDocsView(container);
          showToast(`"${item.judul}" berhasil diarsipkan ke Google Drive.`, 'success');
        } else {
          showToast(res?.error || 'Gagal mengirim ke Google Drive.', 'error');
        }
      } catch (err) {
        showToast('Gagal kirim Drive: ' + err.message, 'error');
      } finally {
        btn.disabled = false;
      }
    });
  });

  // Edit Metadata Modal
  const editModal = container.querySelector('#modal-edit-general-doc');
  const closeEditModal = () => editModal?.classList.add('hidden');
  container.querySelector('#btn-close-gd-edit')?.addEventListener('click', closeEditModal);
  container.querySelector('#btn-cancel-gd-edit')?.addEventListener('click', closeEditModal);

  container.querySelectorAll('.gd-act-edit').forEach(btn => {
    btn.addEventListener('click', () => {
      const item = allDocs.find(d => d.id === btn.dataset.id);
      if (!item || !editModal) return;
      container.querySelector('#gd-edit-id').value = item.id;
      container.querySelector('#gd-edit-judul').value = item.judul || '';
      container.querySelector('#gd-edit-category').value = item.kategori || 'Umum / Lainnya';
      container.querySelector('#gd-edit-folder').value = item.folder || '';
      container.querySelector('#gd-edit-tags').value = Array.isArray(item.tags) ? item.tags.join(', ') : '';
      container.querySelector('#gd-edit-catatan').value = item.catatan || '';
      editModal.classList.remove('hidden');
    });
  });

  container.querySelector('#form-gd-edit')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const docId = container.querySelector('#gd-edit-id')?.value || '';
    const item = allDocs.find(d => d.id === docId);
    if (!item) return;
    const patch = {
      judul: String(container.querySelector('#gd-edit-judul')?.value || '').trim() || item.judul,
      kategori: container.querySelector('#gd-edit-category')?.value || 'Umum / Lainnya',
      folder: String(container.querySelector('#gd-edit-folder')?.value || '').trim(),
      tags: normalizeGeneralDocTags(container.querySelector('#gd-edit-tags')?.value || ''),
      catatan: String(container.querySelector('#gd-edit-catatan')?.value || '').trim()
    };

    if (getStoredAuthToken()) {
      const res = await updateGeneralDocCloud({ docId, patch });
      if (!res?.ok) {
        showToast(res?.error || 'Gagal memperbarui info dokumen.', 'error');
        return;
      }
      if (Array.isArray(res.generalDocuments)) {
        store.setState({ generalDocuments: res.generalDocuments }, false);
        store.saveGeneralDocuments(res.generalDocuments);
      } else {
        store.upsertGeneralDocLocal({ ...item, ...patch });
      }
      if (res.syncRev) setLastKnownSyncRev(res.syncRev);
    } else {
      store.upsertGeneralDocLocal({ ...item, ...patch, updatedAt: new Date().toISOString() });
    }
    closeEditModal();
    renderGeneralDocsView(container);
    showToast('Informasi dokumen diperbarui.', 'success');
  });

  // Bulk Move Modal
  const moveModal = container.querySelector('#modal-move-general-docs');
  const closeMoveModal = () => moveModal?.classList.add('hidden');
  container.querySelector('#btn-close-gd-move')?.addEventListener('click', closeMoveModal);
  container.querySelector('#btn-cancel-gd-move')?.addEventListener('click', closeMoveModal);

  container.querySelector('#btn-gd-bulk-move')?.addEventListener('click', () => {
    if (selectedDocIds.size === 0 || !moveModal) return;
    const sumEl = container.querySelector('#gd-move-summary');
    if (sumEl) sumEl.textContent = `Memindahkan ${selectedDocIds.size} dokumen terpilih ke folder/kategori berikut:`;
    moveModal.classList.remove('hidden');
  });

  container.querySelector('#form-gd-move')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const ids = [...selectedDocIds];
    if (ids.length === 0) return;
    const catVal = container.querySelector('#gd-move-category')?.value || '__keep__';
    const folderVal = String(container.querySelector('#gd-move-folder')?.value || '').trim();
    const patch = { folder: folderVal };
    if (catVal !== '__keep__') patch.kategori = catVal;

    if (getStoredAuthToken()) {
      const res = await updateGeneralDocCloud({ docIds: ids, patch });
      if (!res?.ok) {
        showToast(res?.error || 'Gagal memindahkan folder dokumen.', 'error');
        return;
      }
      if (Array.isArray(res.generalDocuments)) {
        store.setState({ generalDocuments: res.generalDocuments }, false);
        store.saveGeneralDocuments(res.generalDocuments);
      }
      if (res.syncRev) setLastKnownSyncRev(res.syncRev);
    } else {
      for (const id of ids) {
        const cur = allDocs.find(d => d.id === id);
        if (cur) store.upsertGeneralDocLocal({ ...cur, ...patch, updatedAt: new Date().toISOString() });
      }
    }
    closeMoveModal();
    renderGeneralDocsView(container);
    showToast(`${ids.length} dokumen berhasil dipindahkan.`, 'success');
  });

  // Scan Anomali & Rapikan Otomatis dengan Persetujuan
  const scanModal = container.querySelector('#modal-scan-organize-docs');
  const scanSummaryBar = container.querySelector('#gd-scan-summary-bar');
  const scanListEl = container.querySelector('#gd-scan-list');
  const scanSelectedInfoEl = container.querySelector('#gd-scan-selected-info');
  const scanProgWrapEl = container.querySelector('#gd-scan-progress-wrap');
  const scanProgLabelEl = container.querySelector('#gd-scan-progress-label');
  const scanProgPctEl = container.querySelector('#gd-scan-progress-pct');
  const scanProgBarEl = container.querySelector('#gd-scan-progress-bar');
  const btnScanApply = container.querySelector('#btn-gd-scan-apply');
  let activeScanReport = null;
  let scanCheckedIds = new Set();
  let isApplyingScanFixes = false;

  const updateScanSelectedCounter = () => {
    const count = scanCheckedIds.size;
    if (scanSelectedInfoEl) {
      scanSelectedInfoEl.textContent = `${count} berkas disetujui untuk dirapikan`;
    }
    if (btnScanApply) {
      btnScanApply.disabled = isApplyingScanFixes || count === 0;
    }
  };

  const runAndRenderScanModal = () => {
    if (!scanModal) return;
    const latestDocs = store.getGeneralDocuments();
    const latestFolders = store.getGeneralDocFolders();
    activeScanReport = scanGeneralDocsAnomalies(latestDocs, latestFolders, new Date().getFullYear());
    scanCheckedIds = new Set(activeScanReport.anomalies.map(a => a.docId));

    const newFldHtml = activeScanReport.newFoldersToCreate.length > 0
      ? `<span style="font-size:11.5px;color:#0f766e;">&bull; Akan dibuat <strong>${activeScanReport.newFoldersToCreate.length}</strong> folder baru bila disetujui (${activeScanReport.newFoldersToCreate.map(f => `<code>${escapeHtml(f)}</code>`).join(', ')})</span>`
      : '';

    if (scanSummaryBar) {
      if (activeScanReport.anomalyCount === 0) {
        scanSummaryBar.innerHTML = `
          <div style="display:flex;align-items:center;gap:8px;color:#15803d;font-weight:700;font-size:13px;">
            ${uiIcon('checkCircle', 16)}
            <span>Dipindai ${activeScanReport.totalScanned} berkas — Tidak ditemukan anomali penyimpanan!</span>
          </div>
        `;
      } else {
        scanSummaryBar.innerHTML = `
          <div style="display:flex;flex-direction:column;gap:3px;min-width:0;">
            <div style="font-size:13px;font-weight:700;color:#0f172a;">
              Dipindai ${activeScanReport.totalScanned} berkas &bull; Ditemukan <span style="color:#b45309;">${activeScanReport.anomalyCount} anomali</span>
            </div>
            ${newFldHtml}
          </div>
          <label style="display:inline-flex;align-items:center;gap:6px;font-size:12px;font-weight:600;color:#1e293b;cursor:pointer;">
            <input type="checkbox" id="chk-gd-scan-select-all" checked>
            <span>Pilih Semua (${activeScanReport.anomalyCount})</span>
          </label>
        `;
      }
    }

    if (scanListEl) {
      if (activeScanReport.anomalyCount === 0) {
        scanListEl.innerHTML = `
          <div style="padding:36px 20px;text-align:center;color:#475569;border:1px dashed #cbd5e1;border-radius:10px;background:#f8fafc;">
            <div style="color:#16a34a;margin-bottom:8px;">${uiIcon('checkCircle', 28)}</div>
            <div style="font-size:14px;font-weight:700;color:#0f172a;margin-bottom:4px;">Semua Berkas &amp; Folder Sudah Rapi</div>
            <div style="font-size:12.5px;">Seluruh dokumen sudah sesuai kategori, berada di folder yang tepat, dan penamaan berkasnya sudah standar.</div>
          </div>
        `;
      } else {
        scanListEl.innerHTML = activeScanReport.anomalies.map((an) => {
          const typeMeta = getGeneralDocTypeMeta(an.doc);
          const folderChanged = an.recommendedFolder !== an.currentFolder;
          const catChanged = an.recommendedCategory !== an.currentCategory;
          const nameChanged = an.recommendedFileName !== an.currentFileName;
          return `
            <label class="gd-scan-item-row" style="display:flex;align-items:flex-start;gap:10px;padding:10px 12px;border:1px solid #dbe3eb;border-radius:10px;background:#ffffff;cursor:pointer;">
              <input type="checkbox" class="chk-gd-scan-item" data-doc-id="${escapeHtml(an.docId)}" checked style="margin-top:3px;width:15px;height:15px;cursor:pointer;flex-shrink:0;">
              <div style="flex:1;min-width:0;display:flex;flex-direction:column;gap:5px;">
                <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">
                  <div style="font-size:13px;font-weight:700;color:#0f172a;overflow-wrap:anywhere;">
                    <span class="status-chip status-chip-blue" style="font-size:10px;padding:1px 6px;margin-right:4px;">${escapeHtml(typeMeta.extLabel)}</span>
                    ${escapeHtml(an.doc.judul || an.currentFileName)}
                  </div>
                  <span style="font-size:11px;color:#64748b;font-family:Consolas,monospace;">${escapeHtml(an.doc.kodeDokumen || '')}</span>
                </div>

                <div style="display:flex;flex-wrap:wrap;gap:5px;">
                  ${an.reasons.map(r => `<span class="status-chip status-chip-amber" style="font-size:11px;padding:2px 7px;">${uiIcon('alertTriangle', 11)}<span>${escapeHtml(r)}</span></span>`).join('')}
                </div>

                <div style="font-size:11.5px;color:#334155;background:#f8fafc;border:1px solid #e2e8f0;border-radius:7px;padding:7px 9px;display:flex;flex-direction:column;gap:3px;">
                  ${folderChanged ? `
                    <div>
                      <strong>Folder:</strong>
                      <span style="color:#b91c1c;text-decoration:line-through;">${escapeHtml(an.currentFolder || 'Tanpa Folder')}</span>
                      &rarr;
                      <span style="color:#15803d;font-weight:700;">${escapeHtml(an.recommendedFolder)}</span>
                      <span class="status-chip ${an.willCreateFolder ? 'status-chip-blue' : 'status-chip-green'}" style="font-size:10px;padding:1px 6px;margin-left:4px;">
                        ${an.willCreateFolder ? 'Buat Folder Baru' : 'Pakai Folder Ada'}
                      </span>
                    </div>
                  ` : ''}
                  ${catChanged ? `
                    <div>
                      <strong>Kategori:</strong>
                      <span style="color:#b91c1c;text-decoration:line-through;">${escapeHtml(an.currentCategory)}</span>
                      &rarr;
                      <span style="color:#15803d;font-weight:700;">${escapeHtml(an.recommendedCategory)}</span>
                    </div>
                  ` : ''}
                  ${nameChanged ? `
                    <div style="overflow-wrap:anywhere;">
                      <strong>Nama Berkas:</strong>
                      <span style="color:#64748b;">${escapeHtml(an.currentFileName)}</span>
                      &rarr;
                      <span style="color:#15803d;font-weight:700;">${escapeHtml(an.recommendedFileName)}</span>
                    </div>
                  ` : ''}
                </div>
              </div>
            </label>
          `;
        }).join('');
      }
    }

    const selectAllScanChk = scanSummaryBar?.querySelector('#chk-gd-scan-select-all');
    const syncScanAllChk = () => {
      if (!selectAllScanChk || !activeScanReport) return;
      selectAllScanChk.checked = activeScanReport.anomalyCount > 0 && scanCheckedIds.size === activeScanReport.anomalyCount;
    };

    selectAllScanChk?.addEventListener('change', () => {
      const checked = Boolean(selectAllScanChk.checked);
      scanListEl?.querySelectorAll('.chk-gd-scan-item').forEach(chk => {
        chk.checked = checked;
        if (checked) scanCheckedIds.add(chk.dataset.docId);
        else scanCheckedIds.delete(chk.dataset.docId);
      });
      updateScanSelectedCounter();
    });

    scanListEl?.querySelectorAll('.chk-gd-scan-item').forEach(chk => {
      chk.addEventListener('change', () => {
        if (chk.checked) scanCheckedIds.add(chk.dataset.docId);
        else scanCheckedIds.delete(chk.dataset.docId);
        syncScanAllChk();
        updateScanSelectedCounter();
      });
    });

    scanProgWrapEl?.classList.add('hidden');
    updateScanSelectedCounter();
    scanModal.classList.remove('hidden');
  };

  const closeScanModal = () => {
    if (isApplyingScanFixes) return;
    scanModal?.classList.add('hidden');
  };

  container.querySelector('#btn-gd-scan-organize')?.addEventListener('click', runAndRenderScanModal);
  container.querySelector('#btn-gd-mobile-scan')?.addEventListener('click', runAndRenderScanModal);
  container.querySelector('#btn-gd-scan-rescan')?.addEventListener('click', () => {
    if (!isApplyingScanFixes) runAndRenderScanModal();
  });
  container.querySelector('#btn-close-gd-scan')?.addEventListener('click', closeScanModal);
  container.querySelector('#btn-cancel-gd-scan')?.addEventListener('click', closeScanModal);

  btnScanApply?.addEventListener('click', async () => {
    if (isApplyingScanFixes || !activeScanReport) return;
    const targets = activeScanReport.anomalies.filter(a => scanCheckedIds.has(a.docId));
    if (targets.length === 0) return;

    isApplyingScanFixes = true;
    btnScanApply.disabled = true;
    scanProgWrapEl?.classList.remove('hidden');

    const hasCloud = Boolean(getStoredAuthToken());
    let okCount = 0;
    let failCount = 0;
    let latestFolders = null;

    // 1. Daftarkan folder baru yang dibutuhkan terlebih dahulu
    const foldersToRegister = new Map();
    for (const an of targets) {
      if (an.recommendedFolder) {
        foldersToRegister.set(an.recommendedFolder.toLowerCase(), {
          name: an.recommendedFolder,
          group: an.doc.typeGroup || 'documents',
          kategori: an.recommendedCategory || 'Umum / Lainnya'
        });
      }
    }
    for (const fldObj of foldersToRegister.values()) {
      const resFolders = store.upsertGeneralDocFolderLocal(fldObj);
      if (resFolders) latestFolders = resFolders;
    }
    if (hasCloud && latestFolders) {
      try {
        const fRes = await saveGeneralDocFoldersCloud(latestFolders);
        if (fRes?.ok && Array.isArray(fRes.generalDocFolders)) {
          store.setState({ generalDocFolders: fRes.generalDocFolders }, false);
          store.saveGeneralDocFolders(fRes.generalDocFolders);
        }
      } catch {}
    }

    // 2. Terapkan perbaikan metadata per dokumen yang disetujui
    for (let i = 0; i < targets.length; i++) {
      const an = targets[i];
      const pct = Math.round(((i + 0.5) / targets.length) * 100);
      if (scanProgLabelEl) scanProgLabelEl.textContent = `Merapikan (${i + 1}/${targets.length}): ${an.doc.judul || an.currentFileName}...`;
      if (scanProgPctEl) scanProgPctEl.textContent = `${pct}%`;
      if (scanProgBarEl) scanProgBarEl.style.width = `${pct}%`;

      const patch = {
        kategori: an.recommendedCategory,
        folder: an.recommendedFolder,
        fileName: an.recommendedFileName
      };

      try {
        if (hasCloud) {
          const res = await updateGeneralDocCloud({ docId: an.docId, patch });
          if (!res?.ok) throw new Error(res?.error || 'Gagal memperbarui dokumen');
          if (Array.isArray(res.generalDocuments)) {
            store.setState({ generalDocuments: res.generalDocuments }, false);
            store.saveGeneralDocuments(res.generalDocuments);
          } else {
            store.upsertGeneralDocLocal({ ...an.doc, ...patch, updatedAt: new Date().toISOString() });
          }
          if (res.syncRev) setLastKnownSyncRev(res.syncRev);
        } else {
          store.upsertGeneralDocLocal({ ...an.doc, ...patch, updatedAt: new Date().toISOString() });
        }
        okCount += 1;
      } catch {
        failCount += 1;
      }
    }

    if (scanProgPctEl) scanProgPctEl.textContent = '100%';
    if (scanProgBarEl) scanProgBarEl.style.width = '100%';
    isApplyingScanFixes = false;
    scanModal?.classList.add('hidden');
    renderGeneralDocsView(container);
    showToast(
      failCount === 0
        ? `✓ ${okCount} berkas berhasil dirapikan & ditempatkan ke folder yang sesuai!`
        : `Perapihan selesai: ${okCount} berhasil, ${failCount} gagal diperbarui.`,
      failCount === 0 ? 'success' : 'warning'
    );
  });

  // Bulk ZIP Download
  container.querySelector('#btn-gd-bulk-zip')?.addEventListener('click', async () => {
    const ids = [...selectedDocIds];
    if (ids.length === 0) return;
    const ZipCtor = typeof window !== 'undefined' ? window.JSZip : null;
    if (typeof ZipCtor !== 'function') {
      showToast('Pustaka JSZip belum dimuat. Coba refresh halaman.', 'error');
      return;
    }
    showToast(`Mengemas ${ids.length} dokumen ke file ZIP...`, 'info');
    const zip = new ZipCtor();
    const usedNames = new Set();
    let packed = 0;

    for (const id of ids) {
      const item = allDocs.find(d => d.id === id);
      if (!item) continue;
      const rec = await resolveGeneralDocBinary(item);
      if (!rec?.fileBase64) continue;
      let fname = item.fileName || `${item.kodeDokumen || id}`;
      if (item.folder) {
        const safeFolder = String(item.folder).replace(/[\\/:*?"<>|]/g, '_').trim();
        if (safeFolder) fname = `${safeFolder}/${fname}`;
      }
      if (usedNames.has(fname)) {
        fname = fname.replace(/(\.[^/.]+)?$/, `_${packed + 1}$1`);
      }
      usedNames.add(fname);
      zip.file(fname, base64ToUint8Array(rec.fileBase64));
      packed += 1;
    }

    if (packed === 0) {
      showToast('Tidak ada berkas biner yang berhasil diambil untuk ZIP.', 'warning');
      return;
    }
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    const stamp = new Date().toISOString().slice(0, 10);
    downloadFile(zipBlob, `Gudang_Dokumen_${stamp}.zip`);
    showToast(`${packed} dokumen berhasil diunduh dalam 1 file ZIP.`, 'success');
  });

  // Bulk Drive Sync
  container.querySelector('#btn-gd-bulk-drive')?.addEventListener('click', async () => {
    const ids = [...selectedDocIds];
    if (ids.length === 0) return;
    if (!getStoredAuthToken()) {
      showToast('Login cloud diperlukan untuk sinkron Drive.', 'warning');
      return;
    }
    const targets = ids
      .map(id => allDocs.find(d => d.id === id))
      .filter(d => d && !d.driveSynced);
    if (targets.length === 0) {
      showToast('Seluruh dokumen terpilih sudah tersinkron di Google Drive.', 'info');
      return;
    }
    showToast(`Mengirim ${targets.length} dokumen ke Google Drive...`, 'info');
    let ok = 0;
    for (const item of targets) {
      const localFile = await store.getGeneralDocFileLocal(item.id);
      const res = await syncGeneralDocDriveCloud(item.id, localFile?.fileBase64 || '');
      if (res?.ok) {
        ok += 1;
        if (res.item) store.upsertGeneralDocLocal(res.item);
      }
    }
    renderGeneralDocsView(container);
    showToast(`Sinkron Drive massal: ${ok}/${targets.length} dokumen berhasil.`, ok > 0 ? 'success' : 'warning');
  });

  // Delete Confirmation (Single & Bulk)
  const delModal = container.querySelector('#modal-delete-general-doc');
  const delDetailBox = container.querySelector('#gd-del-detail-box');
  const btnConfirmDel = container.querySelector('#btn-confirm-gd-del');
  let pendingDeleteIds = [];

  const closeDelModal = () => {
    pendingDeleteIds = [];
    delModal?.classList.add('hidden');
  };
  container.querySelector('#btn-close-gd-del')?.addEventListener('click', closeDelModal);
  container.querySelector('#btn-cancel-gd-del')?.addEventListener('click', closeDelModal);

  const openDeleteModalForIds = (ids = []) => {
    pendingDeleteIds = ids.filter(Boolean);
    if (pendingDeleteIds.length === 0 || !delModal || !delDetailBox) return;
    if (pendingDeleteIds.length === 1) {
      const item = allDocs.find(d => d.id === pendingDeleteIds[0]);
      delDetailBox.innerHTML = `<strong>${escapeHtml(item?.kodeDokumen || '')}</strong> — ${escapeHtml(item?.judul || '')}<br><small>${escapeHtml(item?.fileName || '')}</small>`;
    } else {
      delDetailBox.innerHTML = `<strong>${pendingDeleteIds.length} dokumen terpilih</strong> akan dihapus permanen dari Gudang Dokumen.`;
    }
    delModal.classList.remove('hidden');
  };

  container.querySelectorAll('.gd-act-delete').forEach(btn => {
    btn.addEventListener('click', () => openDeleteModalForIds([btn.dataset.id]));
  });
  container.querySelector('#btn-gd-bulk-delete')?.addEventListener('click', () => {
    openDeleteModalForIds([...selectedDocIds]);
  });

  btnConfirmDel?.addEventListener('click', async () => {
    if (!canDelete || pendingDeleteIds.length === 0) return;
    const idsToDelete = [...pendingDeleteIds];
    btnConfirmDel.disabled = true;
    try {
      if (getStoredAuthToken()) {
        const res = await deleteGeneralDocCloud(idsToDelete);
        if (!res?.ok) {
          showToast(res?.error || 'Gagal menghapus dokumen dari server.', 'error');
          return;
        }
        if (res.syncRev) setLastKnownSyncRev(res.syncRev);
      }
      store.removeGeneralDocsLocal(idsToDelete);
      idsToDelete.forEach(id => selectedDocIds.delete(id));
      closeDelModal();
      renderGeneralDocsView(container);
      showToast(`${idsToDelete.length} dokumen berhasil dihapus.`, 'success');
    } finally {
      btnConfirmDel.disabled = false;
    }
  });
}
