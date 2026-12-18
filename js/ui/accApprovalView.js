/**
 * accApprovalView.js - Dashboard Prioritas Antrean ACC Kepala Sekolah & Tracking TU
 * Menggunakan aset grafis Pro Mobile resmi dari /img/AI_DocBuilder_Mobile_UI_Assets/
 * dengan tata letak kartu bersih, ilustrasi status, tab tersegmen, dan Live SPA sync.
 */

import { store } from '../state.js';
import {
  canApproveOrRejectAcc,
  isCanvasLockedForUser
} from '../auth/permissions.js';
import {
  approveAccCloud,
  cancelAccCloud,
  rejectAccCloud,
  requestAccCloud
} from '../sync/workspaceClient.js';
import { forcePollNow, setLastKnownSyncRev } from '../sync/liveSync.js';
import { showToast } from './notification.js';
import {
  downloadOutgoingItem,
  ensureOutgoingSnapshotLoaded,
  printOutgoingItem,
  promptOutgoingActionWithChoice,
  renderReadOnlyDocumentHtml,
  syncFrozenPdfArchiveForApprovedOutgoing,
  syncOutgoingPreviewContainer
} from './outgoingLettersView.js';
import { renderPdfBase64ToCanvasGallery } from './printChoiceModal.js';
import { docModelToSmartPages } from './smartWordCanvas.js';
import { smartSearchAndRank } from '../utils/smartSearch.js';
import { uiIcon } from './icons.js';

let activeFilterTab = 'pending'; // 'pending' | 'approved' | 'rejected' | 'all'
let accSearchQuery = '';
let accSortDesc = true;
let mobileInfoDismissed = false;
const selectedAccIds = new Set();

function escHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatShortDateTime(isoStr) {
  if (!isoStr) return '-';
  try {
    const d = new Date(isoStr);
    if (isNaN(d.getTime())) return '-';
    return d.toLocaleString('id-ID', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit'
    });
  } catch {
    return '-';
  }
}

function isItemPending(item) {
  return item?.verificationStatus === 'pending_acc' || item?.accStatus === 'pending';
}

function isItemApproved(item) {
  return item?.verificationStatus === 'sah' || item?.accStatus === 'approved' || item?.isVerifiedSah;
}

function isItemRejected(item) {
  return item?.verificationStatus === 'rejected' || item?.accStatus === 'rejected';
}

function buildFilteredAccItems(allOutgoing = []) {
  let list = allOutgoing.filter(item => {
    if (activeFilterTab === 'pending') return isItemPending(item);
    if (activeFilterTab === 'approved') return isItemApproved(item) && !isItemPending(item);
    if (activeFilterTab === 'rejected') return isItemRejected(item) && !isItemPending(item);
    return isItemPending(item) || isItemApproved(item) || isItemRejected(item) || item?.accStatus === 'cancelled';
  });

  const q = accSearchQuery.trim();
  if (q) {
    return smartSearchAndRank(list, q, item => [
      { value: item.title || '', weight: 4.5, isPrimary: true },
      { value: item.recipientName || '', weight: 4.0, isPrimary: true },
      { value: item.nomorSurat || '', weight: 3.2 },
      { value: item.perihal || '', weight: 2.6, isPrimary: true },
      { value: item.requestedByName || item.recordedBy || '', weight: 2.0 },
      { value: item.typeCode || '', weight: 1.5 }
    ]).map(x => x.item);
  }

  return [...list].sort((a, b) => {
    const seqA = Number(a.sequenceNumber) || 0;
    const seqB = Number(b.sequenceNumber) || 0;
    const yA = Number(a.year || 0);
    const yB = Number(b.year || 0);
    const diff = yA !== yB ? yA - yB : seqA - seqB;
    return accSortDesc ? -diff : diff;
  });
}

function resolveDocTileTone(item) {
  const code = String(item?.typeCode || '').toUpperCase();
  if (isItemRejected(item)) return 'tone-red';
  if (code === 'UND' || code === 'PGL') return 'tone-blue';
  if (code === 'ST' || code === 'KEP') return 'tone-purple';
  return 'tone-green';
}

function renderAccCardsListHtml(items, { canApprove, allPendingCount }) {
  if (items.length === 0) {
    const emptyTitle = accSearchQuery
      ? 'Tidak Ada Surat yang Cocok'
      : activeFilterTab === 'pending'
      ? 'Belum Ada Surat Menunggu ACC Saat Ini'
      : activeFilterTab === 'approved'
      ? 'Belum Ada Surat Disetujui QR'
      : activeFilterTab === 'rejected'
      ? 'Tidak Ada Surat Ditolak'
      : 'Belum Ada Pengajuan ACC';

    const emptyMsg = accSearchQuery
      ? 'Coba kata kunci nomor surat, judul, atau nama penerima lain.'
      : activeFilterTab === 'pending'
      ? (canApprove
          ? 'Semua pengajuan pengesahan QR dari Tata Usaha sudah selesai diproses. Kartu menyala akan langsung muncul otomatis di sini saat ada surat baru diajukan.'
          : 'Saat Anda meminta ACC pengesahan QR Kepala Sekolah, kartu status berputar akan otomatis tampil di sini tanpa perlu refresh.')
      : 'Belum ada catatan pada kategori ini.';

    return `
      <div class="acc-pro-empty-card">
        <img
          src="img/AI_DocBuilder_Mobile_UI_Assets/illustrations/02_empty_queue_approved.svg"
          alt="Ilustrasi Antrean ACC"
          class="acc-empty-artwork"
        />
        <strong>${emptyTitle}</strong>
        <p>${emptyMsg}</p>
        ${activeFilterTab !== 'pending' && allPendingCount > 0 ? `
          <button type="button" id="btn-acc-jump-pending-tab" class="btn btn-sm btn-primary" style="margin-top: 10px;">
            Lihat ${allPendingCount} Surat Menunggu ACC
          </button>
        ` : ''}
      </div>
    `;
  }

  const roleLabels = {
    kepala_sekolah: 'Kepala Sekolah',
    kepsek_dan_tu: 'Kepala Sekolah & TU',
    tata_usaha: 'Tata Usaha (TU)'
  };

  const pendingVisibleIds = new Set(items.filter(isItemPending).map(i => i.id));
  for (const id of [...selectedAccIds]) {
    if (!pendingVisibleIds.has(id)) selectedAccIds.delete(id);
  }
  const allPendingSelected = canApprove && pendingVisibleIds.size > 0 && [...pendingVisibleIds].every(id => selectedAccIds.has(id));

  return `
    ${canApprove && pendingVisibleIds.size > 0 ? `
      <div class="acc-bulk-bar" style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;background:#ecfdf5;border:1px solid #a7f3d0;border-radius:10px;padding:10px 14px;margin-bottom:12px;">
        <label style="display:flex;align-items:center;gap:8px;font-size:12.5px;font-weight:700;color:#065f46;cursor:pointer;">
          <input type="checkbox" id="chk-acc-select-all" ${allPendingSelected ? 'checked' : ''} style="width:16px;height:16px;cursor:pointer;">
          <span>Pilih Semua Menunggu ACC (${pendingVisibleIds.size})</span>
        </label>
        <div style="display:flex;align-items:center;gap:8px;">
          <span id="acc-bulk-count-pill" style="font-size:12px;font-weight:600;color:#047857;">${selectedAccIds.size} dipilih</span>
          <button type="button" id="btn-acc-bulk-approve" class="btn btn-sm btn-primary acc-glow-btn" ${selectedAccIds.size === 0 ? 'disabled' : ''}>
            ${uiIcon('checkCircle', 13)}<span>ACC &amp; Terbitkan QR Sekaligus (${selectedAccIds.size})</span>
          </button>
        </div>
      </div>
    ` : ''}
    <div class="acc-pro-cards-list">
      ${items.map(item => {
        const pending = isItemPending(item);
        const approved = isItemApproved(item) && !pending;
        const rejected = isItemRejected(item) && !pending;
        const toneClass = resolveDocTileTone(item);
        const shortType = String(item.typeCode || 'SURAT').toUpperCase().slice(0, 5);
        const cardStateClass = pending
          ? (canApprove ? 'is-glowing' : 'is-tu-waiting')
          : approved
          ? 'is-approved'
          : rejected
          ? 'is-rejected'
          : '';

        const statusPillHtml = pending
          ? (canApprove
              ? '<span class="acc-pro-status status-glow"><span class="acc-glow-dot"></span> Perlu ACC</span>'
              : '<span class="acc-pro-status status-waiting"><span class="acc-live-spinner acc-spinner-sm"></span> Menunggu ACC</span>')
          : approved
          ? `<span class="acc-pro-status status-approved">${uiIcon('check', 11)}<span>Disetujui</span></span>`
          : rejected
          ? `<span class="acc-pro-status status-rejected">${uiIcon('x', 11)}<span>Ditolak</span></span>`
          : '<span class="acc-pro-status status-neutral">Manual</span>';

        return `
          <article class="acc-pro-card ${cardStateClass}" data-acc-id="${escHtml(item.id)}">
            <div class="acc-pro-card-main">
              ${canApprove && pending ? `
                <label style="display:flex;align-items:center;padding-top:4px;cursor:pointer;" title="Centang untuk ACC Massal">
                  <input type="checkbox" class="chk-acc-card" data-id="${escHtml(item.id)}" ${selectedAccIds.has(item.id) ? 'checked' : ''} style="width:16px;height:16px;cursor:pointer;">
                </label>
              ` : ''}
              <div class="acc-pro-doc-tile acc-doc-code-badge ${toneClass}" aria-hidden="true">
                <span class="acc-doc-fold"></span>
                <span class="acc-doc-code-text">${escHtml(shortType)}</span>
              </div>
              <div class="acc-pro-card-info">
                <div class="acc-pro-card-title-row">
                  <h4 class="acc-pro-card-title">${escHtml(item.title || 'SURAT DINAS')}</h4>
                  ${statusPillHtml}
                </div>
                <div class="acc-pro-card-nomor">No: ${escHtml(item.nomorSurat || '-')}</div>
                <div class="acc-pro-card-meta">
                  <span>${uiIcon('user', 12)}<span>${escHtml(item.requestedByName || item.recordedBy || 'Tata Usaha')}</span></span>
                  <span>${uiIcon('calendar', 12)}<span>${escHtml(formatShortDateTime(item.requestedAt || item.approvedAt || item.recordedAt))}</span></span>
                  <span>${uiIcon('target', 12)}<span>${escHtml(item.recipientName || '-')}</span></span>
                  <span>${uiIcon('penTool', 12)}<span>${escHtml(roleLabels[item.signerRole] || 'Kepala Sekolah')}</span></span>
                </div>
              </div>
            </div>

            ${item.requestNote ? `<div class="acc-card-note">${uiIcon('docClean', 13)}<span>Catatan TU: ${escHtml(item.requestNote)}</span></div>` : ''}
            ${rejected && item.rejectedReason ? `<div class="acc-card-note acc-note-danger">${uiIcon('xCircle', 13)}<span>Alasan Penolakan: ${escHtml(item.rejectedReason)}</span></div>` : ''}

            <div class="acc-pro-card-actions">
              <button type="button" class="btn btn-sm btn-secondary btn-acc-preview" data-id="${escHtml(item.id)}">${uiIcon('eye', 13)}<span>Pratinjau</span></button>
              ${pending && canApprove ? `
                <button type="button" class="btn btn-sm btn-primary acc-glow-btn btn-acc-approve" data-id="${escHtml(item.id)}">${uiIcon('checkCircle', 13)}<span>ACC &amp; Terbitkan QR</span></button>
                <button type="button" class="btn btn-sm btn-danger btn-acc-reject" data-id="${escHtml(item.id)}">${uiIcon('xCircle', 13)}<span>Tolak</span></button>
              ` : pending ? `
                <button type="button" class="btn btn-sm btn-secondary btn-acc-print-manual" data-id="${escHtml(item.id)}">${uiIcon('penTool', 13)}<span>TTD Manual</span></button>
                <button type="button" class="btn btn-sm btn-secondary btn-acc-cancel" data-id="${escHtml(item.id)}">Batalkan</button>
              ` : approved ? `
                <button type="button" class="btn btn-sm btn-primary btn-acc-print-qr" data-id="${escHtml(item.id)}">${uiIcon('printer', 13)}<span>Cetak QR</span></button>
                <button type="button" class="btn btn-sm btn-success btn-acc-docx-qr" data-id="${escHtml(item.id)}">${uiIcon('download', 13)}<span>.docx QR</span></button>
              ` : rejected ? `
                ${!isCanvasLockedForUser(store.getState().authUser) && item.documentSnapshot ? `
                  <button type="button" class="btn btn-sm btn-primary btn-acc-ai-fix" data-id="${escHtml(item.id)}">${uiIcon('bot', 13)}<span>Perbaiki AI (Surgical)</span></button>
                  <button type="button" class="btn btn-sm btn-secondary btn-acc-open-edit" data-id="${escHtml(item.id)}">${uiIcon('edit', 13)}<span>Edit di Kanvas</span></button>
                ` : ''}
                <button type="button" class="btn btn-sm btn-secondary btn-acc-resubmit" data-id="${escHtml(item.id)}">${uiIcon('sendOut', 13)}<span>Ajukan Ulang</span></button>
              ` : ''}
            </div>
          </article>
        `;
      }).join('')}
    </div>
  `;
}

export function renderAccApprovalView(container, { onNavigateTab } = {}) {
  if (!container) return;
  const st = store.getState();
  const user = st.authUser;
  const perms = st.authPermissions || {};
  const allOutgoing = st.outgoingLetters || [];
  const pendingList = allOutgoing.filter(isItemPending);
  const approvedList = allOutgoing.filter(i => isItemApproved(i) && !isItemPending(i));
  const rejectedList = allOutgoing.filter(i => isItemRejected(i) && !isItemPending(i));
  const recentResolved = allOutgoing.filter(i => !isItemPending(i) && (isItemApproved(i) || isItemRejected(i))).slice(0, 3);
  const canApprove = canApproveOrRejectAcc(user);
  const canvasLocked = isCanvasLockedForUser(user);
  const visibleItems = buildFilteredAccItems(allOutgoing);

  container.innerHTML = `
    <div class="view-atmosphere">
      <div class="view-shell acc-approval-shell">

        <!-- HERO CARD DENGAN ILUSTRASI RESMI -->
        <div class="acc-pro-hero-card">
          <div class="acc-pro-hero-grid">
            <div class="acc-pro-hero-text">
              <div class="acc-hero-kicker">MANAJEMEN PERSETUJUAN</div>
              <h2 class="acc-hero-title">Antrean ACC &amp; Pengesahan QR Kepala Sekolah</h2>
              <p class="acc-hero-sub">
                ${canApprove
                  ? 'Daftar surat yang menunggu pengesahan dan tanda tangan digital (Barcode QR) oleh Kepala Sekolah. Tersinkron otomatis ke TU tanpa refresh.'
                  : 'Pantau pengajuan Barcode QR Anda secara live tanpa refresh halaman sambil tetap bebas membuat surat lain.'}
              </p>
            </div>
            <div class="acc-pro-hero-art-wrap" aria-hidden="true">
              <img
                src="img/AI_DocBuilder_Mobile_UI_Assets/illustrations/01_document_qr_approved.svg"
                alt="Pengesahan QR Resmi"
                class="acc-hero-artwork"
              />
            </div>
          </div>

          <!-- 3 BADGE STATUS LIVE -->
          <div class="acc-pro-status-strip">
            <span class="acc-live-badge"><span class="acc-live-dot"></span> Sinkron Live SPA</span>
            <span class="acc-pill-badge ${canvasLocked ? 'is-amber' : 'is-green'}">
              ${canvasLocked ? `${uiIcon('lock', 12)}<span>Kanvas Terkunci (HP)</span>` : `${uiIcon('shieldCheck', 12)}<span>Akses Penuh</span>`}
            </span>
            <span class="acc-pill-badge is-green">${uiIcon('smartphone', 12)}<span>Akses Aktif</span></span>
          </div>

          <!-- 3 STAT CARDS (MENUNGGU ACC, DISETUJUI, TOTAL) -->
          <div class="acc-pro-kpi-row">
            <div class="acc-pro-kpi kpi-green">
              <div class="acc-pro-kpi-icon" aria-hidden="true">
                <img src="img/AI_DocBuilder_Mobile_UI_Assets/icons/icon_archive.svg" alt="" width="16" height="16" />
              </div>
              <div>
                <div class="acc-pro-kpi-label">Menunggu ACC</div>
                <div class="acc-pro-kpi-val"><strong>${pendingList.length}</strong> <span>Surat</span></div>
              </div>
            </div>
            <div class="acc-pro-kpi kpi-blue">
              <div class="acc-pro-kpi-icon" aria-hidden="true">
                <img src="img/AI_DocBuilder_Mobile_UI_Assets/icons/icon_approval.svg" alt="" width="16" height="16" />
              </div>
              <div>
                <div class="acc-pro-kpi-label">Disetujui QR</div>
                <div class="acc-pro-kpi-val"><strong>${approvedList.length}</strong> <span>Surat</span></div>
              </div>
            </div>
            <div class="acc-pro-kpi kpi-purple">
              <div class="acc-pro-kpi-icon" aria-hidden="true">
                <img src="img/AI_DocBuilder_Mobile_UI_Assets/icons/icon_file.svg" alt="" width="16" height="16" />
              </div>
              <div>
                <div class="acc-pro-kpi-label">Total Surat</div>
                <div class="acc-pro-kpi-val"><strong>${allOutgoing.length}</strong> <span>Surat</span></div>
              </div>
            </div>
          </div>

          <!-- BARIS TOMBOL AKSI UTAMA -->
          <div class="acc-pro-cta-row">
            <button type="button" id="btn-acc-primary-cta" class="btn btn-primary acc-pro-btn-main ${canApprove && pendingList.length > 0 ? 'acc-glow-btn' : ''}">
              <img src="img/AI_DocBuilder_Mobile_UI_Assets/icons/icon_scan.svg" alt="" width="15" height="15" class="acc-btn-svg-white" />
              <span>${canApprove
                ? (pendingList.length > 0 ? `ACC Teratas &amp; QR (${pendingList.length})` : 'Scan &amp; ACC QR')
                : 'Buat Surat Baru'}</span>
            </button>
            <button type="button" id="btn-acc-sync-now" class="btn btn-secondary acc-pro-btn-sec">
              ${uiIcon('refresh', 14)}
              <span>Cek Update</span>
            </button>
            <button type="button" id="btn-acc-secondary-cta" class="btn btn-secondary acc-pro-btn-sec">
              ${canApprove ? `${uiIcon('settings', 14)}<span>Setelan</span>` : `${uiIcon('sendOut', 14)}<span>Surat Keluar</span>`}
            </button>
          </div>
        </div>

        <!-- PANEL DAFTAR ANTREAN ACC -->
        <section class="acc-pro-panel">
          <div class="acc-pro-panel-header">
            <div class="acc-pro-panel-title-wrap">
              <img src="img/AI_DocBuilder_Mobile_UI_Assets/icons/icon_file.svg" alt="" width="18" height="18" class="acc-icon-emerald" />
              <h3>${activeFilterTab === 'pending' ? 'Daftar Antrean ACC' : activeFilterTab === 'approved' ? 'Daftar Surat Disetujui QR' : activeFilterTab === 'rejected' ? 'Daftar Surat Ditolak' : 'Semua Riwayat Antrean'}</h3>
            </div>
            <div class="acc-pro-panel-right">
              <span class="acc-count-pill-green">${visibleItems.length} Surat</span>
              <button type="button" id="btn-acc-sort-toggle" class="btn btn-sm btn-secondary acc-sort-btn" title="Ubah urutan terbaru / terlama">
                ${accSortDesc ? `${uiIcon('arrowDown', 13)}<span>Terbaru</span>` : `${uiIcon('arrowUp', 13)}<span>Terlama</span>`}
              </button>
            </div>
          </div>

          <!-- TAB FILTER STATUS -->
          <div class="acc-segmented-tabs" role="tablist">
            <button type="button" class="acc-seg-tab ${activeFilterTab === 'pending' ? 'active' : ''}" data-acc-tab="pending">
              Menunggu (${pendingList.length})
            </button>
            <button type="button" class="acc-seg-tab ${activeFilterTab === 'approved' ? 'active' : ''}" data-acc-tab="approved">
              Disetujui (${approvedList.length})
            </button>
            <button type="button" class="acc-seg-tab ${activeFilterTab === 'rejected' ? 'active' : ''}" data-acc-tab="rejected">
              Ditolak (${rejectedList.length})
            </button>
            <button type="button" class="acc-seg-tab ${activeFilterTab === 'all' ? 'active' : ''}" data-acc-tab="all">
              Semua
            </button>
          </div>

          <!-- PENCARIAN CEPAT -->
          <div class="acc-search-toolbar">
            <div class="acc-search-input-wrap">
              ${uiIcon('search', 15)}
              <input type="text" id="input-acc-search" value="${escHtml(accSearchQuery)}" placeholder="Cari nomor, judul, atau penerima..." autocomplete="off" />
            </div>
          </div>

          <!-- DAFTAR KARTU -->
          <div id="acc-cards-list-host">
            ${renderAccCardsListHtml(visibleItems, { canApprove, allPendingCount: pendingList.length })}
          </div>
        </section>

        <!-- RIWAYAT KEPUTUSAN TERAKHIR (RINGKAS) -->
        ${activeFilterTab === 'pending' ? `
          <section class="acc-pro-panel" style="margin-top: 12px;">
            <div class="acc-pro-panel-header">
              <div class="acc-pro-panel-title-wrap">
                <img src="img/AI_DocBuilder_Mobile_UI_Assets/icons/icon_history.svg" alt="" width="18" height="18" class="acc-icon-emerald" />
                <h3>Riwayat Keputusan Terakhir</h3>
              </div>
              <button type="button" id="btn-acc-see-history" class="acc-link-all-btn">Lihat Semua ›</button>
            </div>
            <div style="margin-bottom: 10px;">
              <span class="acc-pill-badge ${perms.allowTuSignPrincipal ? 'is-green' : 'is-amber'}">
                ${perms.allowTuSignPrincipal ? `${uiIcon('unlock', 12)}<span>Delegasi Kepsek ke TU: Aktif</span>` : `${uiIcon('lock', 12)}<span>Delegasi Kepsek ke TU: Terkunci (Mode Antrean ACC)</span>`}
              </span>
            </div>
            ${recentResolved.length === 0 ? `
              <div style="font-size: 12.5px; color: #64748b; padding: 6px 2px;">
                Belum ada keputusan ACC (Disetujui / Ditolak) sebelumnya.
              </div>
            ` : `
              <div class="acc-pro-cards-list">
                ${recentResolved.map(item => {
                  const approved = isItemApproved(item);
                  const tone = resolveDocTileTone(item);
                  const shortCode = String(item.typeCode || 'SURAT').toUpperCase().slice(0, 5);
                  return `
                    <div class="acc-pro-card acc-history-mini-card" data-acc-id="${escHtml(item.id)}">
                      <div class="acc-pro-card-main">
                        <div class="acc-pro-doc-tile acc-doc-code-badge ${tone}" aria-hidden="true">
                          <span class="acc-doc-fold"></span>
                          <span class="acc-doc-code-text">${escHtml(shortCode)}</span>
                        </div>
                        <div class="acc-pro-card-info">
                          <div class="acc-pro-card-title-row">
                            <h4 class="acc-pro-card-title">${escHtml(item.title)}</h4>
                            <span class="acc-pro-status ${approved ? 'status-approved' : 'status-rejected'}">
                              ${approved ? `${uiIcon('check', 11)}<span>Disetujui</span>` : `${uiIcon('x', 11)}<span>Ditolak</span>`}
                            </span>
                          </div>
                          <div class="acc-pro-card-nomor">No: ${escHtml(item.nomorSurat)}</div>
                          <div class="acc-pro-card-meta">
                            <span>${uiIcon('calendar', 12)}<span>${escHtml(formatShortDateTime(item.approvedAt || item.rejectedAt || item.recordedAt))}</span></span>
                            <span>${uiIcon('target', 12)}<span>${escHtml(item.recipientName || '-')}</span></span>
                          </div>
                        </div>
                      </div>
                    </div>
                  `;
                }).join('')}
              </div>
            `}
          </section>
        ` : ''}

        <!-- BANNER INFO AKSES MOBILE / KUNCI KANVAS PC -->
        ${!mobileInfoDismissed ? `
          <div class="acc-pro-footer-banner" id="acc-mobile-info-banner">
            <div class="acc-pro-footer-banner-text">
              <div class="acc-pro-footer-kicker" style="display:flex;align-items:center;gap:6px;">
                ${uiIcon('sparkle', 13)}
                <span>${canvasLocked ? 'Akses Kepala Sekolah di HP' : 'Akses ACC Kapan Saja, di Mana Saja'}</span>
              </div>
              <p>
                ${canvasLocked
                  ? 'Kelola persetujuan QR, lihat Surat Keluar, dan atur Setelan Delegasi langsung dari HP. Edit kanvas tetap dikunci khusus Komputer / Laptop / PC.'
                  : 'Kelola permintaan & persetujuan surat QR secara aman, real-time, dan tersinkron ke Google Drive.'}
              </p>
            </div>
            <img
              src="img/AI_DocBuilder_Mobile_UI_Assets/illustrations/03_mobile_qr_approved.svg"
              alt="Verifikasi QR Mobile"
              class="acc-footer-banner-art"
            />
            <button type="button" id="btn-dismiss-mobile-banner" class="acc-pro-dismiss-btn" title="Tutup info" aria-label="Tutup">${uiIcon('x', 13)}</button>
          </div>
        ` : ''}

      </div>
    </div>

    <!-- MODAL PRATINJAU SURAT ANTREAN ACC -->
    <div id="modal-acc-preview" class="modal-overlay hidden">
      <div class="modal-card modal-card-large">
        <div class="modal-header" style="display:flex;align-items:center;justify-content:space-between;border-bottom:1px solid #e2e8f0;padding-bottom:12px;margin-bottom:12px;">
          <div>
            <h3 id="modal-acc-preview-title" style="margin:0;font-size:16px;">Pratinjau Surat</h3>
            <p id="modal-acc-preview-sub" style="margin:3px 0 0 0;font-size:12px;color:#64748b;"></p>
          </div>
          <button type="button" id="btn-close-acc-preview" class="btn btn-sm btn-secondary">${uiIcon('x', 13)}<span>Tutup</span></button>
        </div>
        <div id="modal-acc-preview-body" style="max-height:70dvh;overflow-y:auto;background:#e2e8f0;padding:14px;border-radius:10px;"></div>
      </div>
    </div>

    <!-- MODAL PENOLAKAN ACC -->
    <div id="modal-acc-reject" class="modal-overlay hidden">
      <div class="modal-card" style="max-width:460px;">
        <div class="modal-header">
          <h3 style="color:#b91c1c;">${uiIcon('xCircle', 16)}<span>Tolak Permintaan ACC Surat</span></h3>
        </div>
        <p id="reject-acc-target-info" style="font-size:12.5px;color:#475569;margin:8px 0 12px 0;"></p>
        <div class="form-group">
          <label for="input-acc-reject-reason">Alasan Penolakan / Catatan Revisi untuk TU:</label>
          <textarea id="input-acc-reject-reason" class="form-control" rows="3" placeholder="Misal: Perbaiki tanggal pelaksanaan atau nama penerima terlebih dahulu."></textarea>
        </div>
        <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:14px;">
          <button type="button" id="btn-cancel-acc-reject" class="btn btn-secondary">Batal</button>
          <button type="button" id="btn-confirm-acc-reject" class="btn btn-danger">Kirim Penolakan ke TU</button>
        </div>
      </div>
    </div>
  `;

  const refreshListOnly = () => {
    const host = container.querySelector('#acc-cards-list-host');
    if (!host) return;
    const latestAll = store.getState().outgoingLetters || [];
    const itemsNow = buildFilteredAccItems(latestAll);
    const pendingTotal = latestAll.filter(isItemPending).length;
    host.innerHTML = renderAccCardsListHtml(itemsNow, { canApprove, allPendingCount: pendingTotal });
    bindAccCardActions(container, { onNavigateTab });
  };

  const btnPrimary = container.querySelector('#btn-acc-primary-cta');
  if (btnPrimary) {
    btnPrimary.onclick = () => {
      if (canApprove) {
        if (activeFilterTab !== 'pending') {
          activeFilterTab = 'pending';
          renderAccApprovalView(container, { onNavigateTab });
          return;
        }
        const firstCard = container.querySelector('.acc-pro-card.is-glowing');
        if (firstCard) {
          firstCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
          firstCard.querySelector('.btn-acc-preview')?.click();
        } else {
          showToast('Belum ada surat menunggu ACC saat ini.', 'info');
        }
      } else if (typeof onNavigateTab === 'function') {
        onNavigateTab('canvas');
      }
    };
  }

  const btnSec = container.querySelector('#btn-acc-secondary-cta');
  if (btnSec && typeof onNavigateTab === 'function') {
    btnSec.onclick = () => onNavigateTab(canApprove ? 'access' : 'outgoing');
  }

  const btnSeeHistory = container.querySelector('#btn-acc-see-history');
  if (btnSeeHistory) {
    btnSeeHistory.onclick = () => {
      activeFilterTab = 'approved';
      renderAccApprovalView(container, { onNavigateTab });
    };
  }

  const btnSync = container.querySelector('#btn-acc-sync-now');
  if (btnSync) {
    btnSync.onclick = async () => {
      btnSync.disabled = true;
      const changed = await forcePollNow();
      btnSync.disabled = false;
      renderAccApprovalView(container, { onNavigateTab });
      showToast(changed ? 'Data antrean ACC diperbarui dari server.' : 'Data antrean sudah paling baru.', 'info');
    };
  }

  const btnDismissBanner = container.querySelector('#btn-dismiss-mobile-banner');
  if (btnDismissBanner) {
    btnDismissBanner.onclick = () => {
      mobileInfoDismissed = true;
      container.querySelector('#acc-mobile-info-banner')?.remove();
    };
  }

  container.querySelectorAll('.acc-seg-tab').forEach(tabBtn => {
    tabBtn.onclick = () => {
      activeFilterTab = tabBtn.dataset.accTab || 'pending';
      renderAccApprovalView(container, { onNavigateTab });
    };
  });

  const searchEl = container.querySelector('#input-acc-search');
  if (searchEl) {
    searchEl.addEventListener('input', () => {
      accSearchQuery = searchEl.value;
      refreshListOnly();
    });
  }

  const sortBtn = container.querySelector('#btn-acc-sort-toggle');
  if (sortBtn) {
    sortBtn.onclick = () => {
      accSortDesc = !accSortDesc;
      renderAccApprovalView(container, { onNavigateTab });
    };
  }

  const previewModal = container.querySelector('#modal-acc-preview');
  const closePreview = container.querySelector('#btn-close-acc-preview');
  if (closePreview && previewModal) {
    closePreview.onclick = () => previewModal.classList.add('hidden');
  }

  const rejectModal = container.querySelector('#modal-acc-reject');
  const btnCancelReject = container.querySelector('#btn-cancel-acc-reject');
  if (btnCancelReject && rejectModal) {
    btnCancelReject.onclick = () => rejectModal.classList.add('hidden');
  }

  bindAccCardActions(container, { onNavigateTab });
}

function bindAccCardActions(container, { onNavigateTab } = {}) {
  const previewModal = container.querySelector('#modal-acc-preview');
  const rejectModal = container.querySelector('#modal-acc-reject');
  const rejectInfo = container.querySelector('#reject-acc-target-info');
  const rejectInput = container.querySelector('#input-acc-reject-reason');
  const btnConfirmReject = container.querySelector('#btn-confirm-acc-reject');

  const btnJumpPending = container.querySelector('#btn-acc-jump-pending-tab');
  if (btnJumpPending) {
    btnJumpPending.onclick = () => {
      activeFilterTab = 'pending';
      renderAccApprovalView(container, { onNavigateTab });
    };
  }

  const syncAccBulkBarUi = () => {
    const bulkBtn = container.querySelector('#btn-acc-bulk-approve');
    const pill = container.querySelector('#acc-bulk-count-pill');
    const selectAllChk = container.querySelector('#chk-acc-select-all');
    const chks = [...container.querySelectorAll('.chk-acc-card')];
    const cnt = selectedAccIds.size;
    if (pill) pill.textContent = `${cnt} dipilih`;
    if (bulkBtn) {
      bulkBtn.disabled = cnt === 0;
      bulkBtn.innerHTML = `${uiIcon('checkCircle', 13)}<span>ACC &amp; Terbitkan QR Sekaligus (${cnt})</span>`;
    }
    if (selectAllChk && chks.length > 0) {
      selectAllChk.checked = chks.every(c => c.checked);
    }
  };

  container.querySelector('#chk-acc-select-all')?.addEventListener('change', (e) => {
    const checked = Boolean(e.target.checked);
    container.querySelectorAll('.chk-acc-card').forEach((chk) => {
      chk.checked = checked;
      if (checked) selectedAccIds.add(chk.dataset.id);
      else selectedAccIds.delete(chk.dataset.id);
    });
    syncAccBulkBarUi();
  });

  container.querySelectorAll('.chk-acc-card').forEach((chk) => {
    chk.addEventListener('change', () => {
      if (chk.checked) selectedAccIds.add(chk.dataset.id);
      else selectedAccIds.delete(chk.dataset.id);
      syncAccBulkBarUi();
    });
  });

  const btnAccBulkApprove = container.querySelector('#btn-acc-bulk-approve');
  if (btnAccBulkApprove) {
    btnAccBulkApprove.onclick = async () => {
      const ids = [...selectedAccIds];
      if (ids.length === 0) return;
      btnAccBulkApprove.disabled = true;
      let okCount = 0;
      let failCount = 0;
      for (let idx = 0; idx < ids.length; idx++) {
        const item = store.getOutgoingLetters().find(x => x.id === ids[idx]);
        if (!item) { failCount += 1; continue; }
        btnAccBulkApprove.innerHTML = `${uiIcon('loader', 13, 'spin-icon')}<span>Meng-ACC (${idx + 1}/${ids.length})...</span>`;
        const res = await approveAccCloud({
          outgoingId: item.id,
          signerRole: item.signerRole || 'kepala_sekolah',
          verificationOrigin: window.location.origin
        });
        if (res?.ok && res?.item) {
          okCount += 1;
          store.upsertOutgoingLetterFromCloud(res.item);
          await syncFrozenPdfArchiveForApprovedOutgoing(res.item);
          if (res.syncRev) setLastKnownSyncRev(res.syncRev);
          selectedAccIds.delete(item.id);
        } else {
          failCount += 1;
        }
      }
      showToast(
        `ACC Massal selesai: ${okCount} surat disetujui & Barcode QR aktif${failCount > 0 ? ` (${failCount} gagal)` : ''}.`,
        okCount > 0 ? 'success' : 'error'
      );
      renderAccApprovalView(container, { onNavigateTab });
    };
  }

  container.querySelectorAll('.btn-acc-preview').forEach(btn => {
    btn.onclick = async () => {
      const baseItem = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!baseItem || !previewModal) return;
      container.querySelector('#modal-acc-preview-title').textContent = `${baseItem.title} (#${String(baseItem.sequenceNumber || 0).padStart(3, '0')})`;
      container.querySelector('#modal-acc-preview-sub').textContent = `${baseItem.nomorSurat} • ${baseItem.recipientName}`;
      const bodyEl = container.querySelector('#modal-acc-preview-body');
      bodyEl.innerHTML = `<div style="padding:28px;text-align:center;color:#475569;font-size:13px;">Memuat tata letak dokumen...</div>`;
      previewModal.classList.remove('hidden');

      const item = await ensureOutgoingSnapshotLoaded(baseItem);
      if (!previewModal.isConnected || previewModal.classList.contains('hidden')) return;
      if (item?.archivedPdfBase64) {
        bodyEl.innerHTML = `<div id="acc-pdf-gallery" style="display:flex;flex-direction:column;align-items:center;gap:12px;"></div>`;
        await renderPdfBase64ToCanvasGallery(item.archivedPdfBase64, bodyEl.querySelector('#acc-pdf-gallery')).catch(() => {
          bodyEl.innerHTML = `<div class="outgoing-preview-stack">${renderReadOnlyDocumentHtml(item)}</div>`;
          requestAnimationFrame(() => syncOutgoingPreviewContainer(bodyEl, item));
        });
      } else {
        bodyEl.innerHTML = `<div class="outgoing-preview-stack">${renderReadOnlyDocumentHtml(item)}</div>`;
        requestAnimationFrame(() => syncOutgoingPreviewContainer(bodyEl, item));
      }
    };
  });

  container.querySelectorAll('.btn-acc-approve').forEach(btn => {
    btn.onclick = async () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item) return;
      btn.disabled = true;
      btn.innerHTML = `${uiIcon('loader', 13, 'spin-icon')}<span>Meng-ACC &amp; QR...</span>`;
      const res = await approveAccCloud({
        outgoingId: item.id,
        signerRole: item.signerRole || 'kepala_sekolah',
        verificationOrigin: window.location.origin
      });
      if (!res.ok || !res.item) {
        btn.disabled = false;
        btn.innerHTML = `${uiIcon('checkCircle', 13)}<span>ACC &amp; Terbitkan QR</span>`;
        showToast(res.error || 'Gagal menyetujui ACC.', 'error');
        return;
      }
      store.upsertOutgoingLetterFromCloud(res.item);
      await syncFrozenPdfArchiveForApprovedOutgoing(res.item);
      if (res.syncRev) setLastKnownSyncRev(res.syncRev);
      showToast(`Surat #${String(item.sequenceNumber || 0).padStart(3, '0')} di-ACC! Barcode QR aktif & tersinkron ke TU.`, 'success');
      renderAccApprovalView(container, { onNavigateTab });
    };
  });

  container.querySelectorAll('.btn-acc-reject').forEach(btn => {
    btn.onclick = () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item || !rejectModal) return;
      if (rejectInfo) rejectInfo.textContent = `#${String(item.sequenceNumber || 0).padStart(3, '0')} • ${item.nomorSurat} (${item.title})`;
      if (rejectInput) rejectInput.value = '';
      rejectModal.classList.remove('hidden');
      if (btnConfirmReject) {
        btnConfirmReject.onclick = async () => {
          btnConfirmReject.disabled = true;
          btnConfirmReject.textContent = 'Mengirim...';
          const reason = rejectInput?.value?.trim() || 'Perlu revisi sebelum pengesahan Kepala Sekolah.';
          const res = await rejectAccCloud({ outgoingId: item.id, reason });
          btnConfirmReject.disabled = false;
          btnConfirmReject.textContent = 'Kirim Penolakan ke TU';
          if (!res.ok || !res.item) {
            showToast(res.error || 'Gagal menolak pengajuan ACC.', 'error');
            return;
          }
          store.upsertOutgoingLetterFromCloud(res.item);
          if (res.syncRev) setLastKnownSyncRev(res.syncRev);
          rejectModal.classList.add('hidden');
          showToast('Pengajuan ACC ditolak dan catatan revisi dikirim ke TU.', 'info');
          renderAccApprovalView(container, { onNavigateTab });
        };
      }
    };
  });

  container.querySelectorAll('.btn-acc-cancel').forEach(btn => {
    btn.onclick = async () => {
      btn.disabled = true;
      btn.textContent = 'Membatalkan...';
      const res = await cancelAccCloud(btn.dataset.id);
      if (!res.ok || !res.item) {
        btn.disabled = false;
        btn.textContent = 'Batalkan';
        showToast(res.error || 'Gagal membatalkan pengajuan ACC.', 'error');
        return;
      }
      store.upsertOutgoingLetterFromCloud(res.item);
      await syncFrozenPdfArchiveForApprovedOutgoing(res.item);
      if (res.syncRev) setLastKnownSyncRev(res.syncRev);
      showToast('Pengajuan ACC dibatalkan.', 'info');
      renderAccApprovalView(container, { onNavigateTab });
    };
  });

  container.querySelectorAll('.btn-acc-print-manual').forEach(btn => {
    btn.onclick = () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) printOutgoingItem(item, { mode: 'manual' });
    };
  });

  container.querySelectorAll('.btn-acc-print-qr').forEach(btn => {
    btn.onclick = () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) promptOutgoingActionWithChoice(item, 'print', container);
    };
  });

  container.querySelectorAll('.btn-acc-docx-qr').forEach(btn => {
    btn.onclick = () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) downloadOutgoingItem(item, { mode: 'qr' });
    };
  });

  const openRejectedInEditor = async (rawItem, { autoRunAi = false } = {}) => {
    const item = await ensureOutgoingSnapshotLoaded(rawItem);
    const snap = item?.documentSnapshot;
    const snapPages = Array.isArray(item?.smartPagesSnapshot?.pages) && item.smartPagesSnapshot.pages.length > 0
      ? item.smartPagesSnapshot.pages
      : null;
    if (!snap && !snapPages) {
      showToast('Snapshot isi surat tidak tersedia untuk diedit.', 'warning');
      return;
    }
    const clonedSnap = snap ? JSON.parse(JSON.stringify(snap)) : null;
    store.setPendingKepsekRevision({
      outgoingId: item.id,
      nomorSurat: item.nomorSurat || '-',
      title: item.title || 'Surat Dinas',
      reason: item.rejectedReason || 'Perlu penyesuaian data sebelum pengesahan QR.',
      rejectedByName: item.rejectedByName || 'Kepala Sekolah',
      rejectedAt: item.rejectedAt || '',
      signerRole: item.signerRole || 'kepala_sekolah',
      autoRunAi
    });

    const itemSchool = store.getEffectiveSchoolForDocument(clonedSnap || item);
    const smartPages = snapPages
      ? snapPages.map(p => ({ ...p }))
      : (Array.isArray(clonedSnap?.pages)
          ? clonedSnap.pages
          : docModelToSmartPages(clonedSnap, itemSchool).pages);
    store.setState({
      ...(clonedSnap ? { document: clonedSnap } : {}),
      smartDocument: {
        pages: smartPages,
        targetUnitId: itemSchool.unitId,
        schoolProfile: itemSchool,
        meta: clonedSnap?.meta || { title: item.title, nomorSurat: item.nomorSurat }
      },
      activeSmartVaultId: null
    }, false);
    onNavigateTab?.('smart-canvas');
  };

  container.querySelectorAll('.btn-acc-ai-fix').forEach(btn => {
    btn.onclick = () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) openRejectedInEditor(item, { autoRunAi: true });
    };
  });

  container.querySelectorAll('.btn-acc-open-edit').forEach(btn => {
    btn.onclick = () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (item) openRejectedInEditor(item, { autoRunAi: false });
    };
  });

  container.querySelectorAll('.btn-acc-resubmit').forEach(btn => {
    btn.onclick = async () => {
      const item = store.getOutgoingLetters().find(x => x.id === btn.dataset.id);
      if (!item) return;
      btn.disabled = true;
      btn.textContent = 'Mengajukan...';
      const res = await requestAccCloud({
        outgoingId: item.id,
        signerRole: item.signerRole || 'kepala_sekolah',
        requestNote: 'Pengajuan ulang ACC Kepala Sekolah'
      });
      if (!res.ok || !res.item) {
        btn.disabled = false;
        btn.innerHTML = `${uiIcon('sendOut', 13)}<span>Ajukan Ulang</span>`;
        showToast(res.error || 'Gagal mengajukan ulang ACC.', 'error');
        return;
      }
      store.upsertOutgoingLetterFromCloud(res.item);
      await syncFrozenPdfArchiveForApprovedOutgoing(res.item);
      if (res.syncRev) setLastKnownSyncRev(res.syncRev);
      showToast('Pengajuan ulang dikirim ke antrean ACC Kepala Sekolah!', 'success');
      renderAccApprovalView(container, { onNavigateTab });
    };
  });
}
