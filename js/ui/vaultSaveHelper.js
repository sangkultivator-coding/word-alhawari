/**
 * vaultSaveHelper.js - Pembantu Bersama Status Badge & Proteksi Penyimpanan Master Terkunci (⭐)
 * Dipakai bersama oleh Lembar Kerja Word dan Word Pro agar perilaku Save / Save As konsisten.
 */

import { extractDocumentMetadata, enhanceDocumentMetadataWithAi } from '../letters/smartNaming.js';
import { getActiveAiConfig } from '../ai/client.js';

function escapeLocalHtml(str = '') {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Memperbarui teks & warna badge status file Gudang di bar status bawah kanvas.
 */
export function renderCanvasVaultBadge(badgeEl, activeEntry) {
  if (!badgeEl) return;
  if (activeEntry) {
    const isLockedMaster = Boolean(activeEntry.isLockedTemplate || activeEntry.isMasterTemplate);
    badgeEl.textContent = isLockedMaster
      ? `Master: ${activeEntry.title}`
      : `Gudang: ${activeEntry.title}`;
    badgeEl.classList.add('is-linked');
    badgeEl.classList.toggle('is-master-locked', isLockedMaster);
    badgeEl.title = isLockedMaster
      ? `"${activeEntry.title}" dikunci sebagai Master Template. Tekan Ctrl+S untuk Save As salinan aman atau Ctrl+Shift+S.`
      : `Mengedit "${activeEntry.title}". Tekan Ctrl+S untuk simpan atau Ctrl+Shift+S untuk Save As.`;
  } else {
    badgeEl.textContent = 'Draf Baru';
    badgeEl.classList.remove('is-linked', 'is-master-locked');
    badgeEl.title = 'Dokumen baru belum disimpan ke Gudang. Tekan Ctrl+S untuk menyimpan pertama kali.';
  }
}

/**
 * Menampilkan dialog proteksi saat pengguna menekan Simpan (Ctrl+S) pada dokumen berstatus ⭐ Master Terkunci.
 */
export function openLockedMasterSaveChoiceModal(modalRoot, activeEntry, { clearAfterSave = false, onSaveAsCopy, onUnlockAndSave } = {}) {
  if (!modalRoot || !activeEntry) return;
  const safeTitle = escapeLocalHtml(activeEntry.title || 'Master Template');

  modalRoot.innerHTML = `
    <div class="modal-overlay">
      <div class="modal-box" style="max-width: 490px; width: 92%;">
        <div class="modal-header">
          <h3>🔒⭐ Dokumen Master Terkunci</h3>
          <button type="button" class="btn-icon" id="lock-save-close">&times;</button>
        </div>
        <div class="modal-body" style="display: grid; gap: 12px;">
          <div class="auth-alert" style="background: #fffbeb; border-color: #f59e0b; color: #92400e; font-size: 12.5px; line-height: 1.5;">
            <strong>"${safeTitle}"</strong> sedang ditandai sebagai <strong>⭐ Master Template Terkunci</strong> untuk menjaga keaslian acuan AI Copilot.
            Pilih <strong>Save As Salinan Baru</strong> agar Master asli tetap aman, atau buka kunci bila memang ingin menimpanya.
          </div>
        </div>
        <div class="modal-footer" style="display: flex; flex-wrap: wrap; gap: 8px; justify-content: flex-end;">
          <button type="button" class="btn btn-secondary" id="lock-save-cancel">Batal</button>
          <button type="button" class="btn btn-secondary" id="lock-save-unlock" style="border-color: #d97706; color: #92400e;" title="Membuka kunci Master ini dan menyimpan perubahan langsung ke dalamnya">
            🔓 Buka Kunci &amp; Timpa Master
          </button>
          <button type="button" class="btn btn-primary" id="lock-save-copy">
            📄 ${clearAfterSave ? 'Save As Salinan Baru & Kosongkan' : 'Save As Salinan Baru'}
          </button>
        </div>
      </div>
    </div>`;

  const close = () => { modalRoot.innerHTML = ''; };
  modalRoot.querySelector('#lock-save-close')?.addEventListener('click', close);
  modalRoot.querySelector('#lock-save-cancel')?.addEventListener('click', close);
  modalRoot.querySelector('#lock-save-copy')?.addEventListener('click', () => {
    close();
    if (typeof onSaveAsCopy === 'function') onSaveAsCopy();
  });
  modalRoot.querySelector('#lock-save-unlock')?.addEventListener('click', () => {
    close();
    if (typeof onUnlockAndSave === 'function') onUnlockAndSave();
  });
}

/**
 * Toolbar ringkas untuk pindai ulang Format Sistem maupun Pindai AI pada modal simpan/catat surat.
 */
export function buildMetaAutoScanBarHtml({ statusText = 'Terisi otomatis dari dokumen. Klik nilai untuk mengubah.' } = {}) {
  return `
    <div class="meta-scan-bar">
      <span class="meta-scan-status" data-meta-scan-status="true">${escapeLocalHtml(statusText)}</span>
      <div class="meta-scan-actions">
        <button type="button" class="meta-scan-btn" data-meta-action="system">Format sistem</button>
        <button type="button" class="meta-scan-btn meta-scan-btn-ai" data-meta-action="ai">Pindai ulang</button>
      </div>
    </div>
  `.trim();
}

export function buildVaultSaveScanBarHtml({ statusText = 'Dipindai & dirapikan oleh AI' } = {}) {
  const SPARK_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3l1.6 4.9L18.5 9.5l-4.9 1.6L12 16l-1.6-4.9-4.9-1.6 4.9-1.6L12 3z"/><path d="M19 15l.8 2.2L22 18l-2.2.8L19 21l-.8-2.2L16 18l2.2-.8L19 15z"/></svg>';
  const SLIDERS_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="4" y1="7" x2="20" y2="7"/><circle cx="9" cy="7" r="2" fill="#FFFFFF"/><line x1="4" y1="12" x2="20" y2="12"/><circle cx="15" cy="12" r="2" fill="#FFFFFF"/><line x1="4" y1="17" x2="20" y2="17"/><circle cx="11" cy="17" r="2" fill="#FFFFFF"/></svg>';
  const REFRESH_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12a9 9 0 1 1-2.64-6.36"/><polyline points="21 3 21 9 15 9"/></svg>';
  return `
    <div class="vault-save-scan-bar">
      <div class="vault-save-scan-left">
        <span class="vault-save-scan-status" data-meta-scan-status="true">${escapeLocalHtml(statusText)}</span>
        <span class="vault-save-scan-spark" aria-hidden="true">${SPARK_SVG}</span>
      </div>
      <div class="vault-save-scan-actions">
        <button type="button" class="vault-save-tool-btn" data-meta-action="system">${SLIDERS_SVG}<span>Format sistem</span></button>
        <button type="button" class="vault-save-tool-btn" data-meta-action="ai">${REFRESH_SVG}<span>Pindai ulang</span></button>
      </div>
    </div>
  `.trim();
}

export const VAULT_CATEGORY_PRESETS = Object.freeze([
  'Surat Pemberitahuan',
  'Surat Keterangan',
  'Surat Undangan',
  'Surat Tugas',
  'Surat Permohonan',
  'Surat Keputusan',
  'Surat Edaran',
  'Surat Peringatan',
  'Surat Pengantar',
  'Surat Rekomendasi',
  'Berita Acara',
  'Surat Dinas Umum'
]);

export function buildVaultCategoryOptionsHtml(selectedCategory = '') {
  const clean = String(selectedCategory || '').trim() || 'Surat Dinas Umum';
  const list = VAULT_CATEGORY_PRESETS.includes(clean)
    ? VAULT_CATEGORY_PRESETS
    : [clean, ...VAULT_CATEGORY_PRESETS];
  return list
    .map((cat) => `<option value="${escapeLocalHtml(cat)}" ${cat === clean ? 'selected' : ''}>${escapeLocalHtml(cat)}</option>`)
    .join('');
}

/**
 * Menghubungkan tombol Format Sistem & Pindai AI serta auto-scan AI non-blocking bila API key aktif.
 */
export function wireMetaAutoScanBar({
  rootEl,
  getContext,
  fields = {},
  forTemplate = false,
  autoAiOnOpen = true,
  onMetaApplied = null
} = {}) {
  if (!rootEl) return () => {};
  const statusEl = rootEl.querySelector('[data-meta-scan-status="true"]');
  const btnSys = rootEl.querySelector('[data-meta-action="system"]');
  const btnAi = rootEl.querySelector('[data-meta-action="ai"]');

  let userEdited = false;
  let activeAbort = null;
  let disposed = false;

  const markEdited = () => { userEdited = true; };
  [fields.titleEl, fields.recipientEl, fields.perihalEl, fields.dateEl, fields.categoryEl]
    .filter(Boolean)
    .forEach((el) => el.addEventListener('input', markEdited));

  const applyMeta = (meta, sourceLabel = 'Format sistem diterapkan') => {
    if (!meta || disposed) return;
    if (fields.titleEl) {
      fields.titleEl.value = meta.formattedTitle || meta.rawTitle || fields.titleEl.value;
      fields.titleEl.dispatchEvent(new Event('input', { bubbles: true }));
      // Dispatch input tidak boleh dianggap manual edit saat baru di-set oleh sistem/AI
      userEdited = false;
    }
    if (fields.perihalEl) fields.perihalEl.value = meta.perihal || meta.keperluan || '';
    if (fields.recipientEl) fields.recipientEl.value = meta.recipientName || '';
    if (fields.dateEl && meta.tanggalSurat) fields.dateEl.value = meta.tanggalSurat;
    if (fields.categoryEl && meta.category) fields.categoryEl.value = meta.category;
    if (fields.typeSelectEl && meta.typeCode) fields.typeSelectEl.value = meta.typeCode;
    if (statusEl) statusEl.textContent = sourceLabel;
    if (typeof onMetaApplied === 'function') onMetaApplied(meta);
  };

  if (btnSys) {
    btnSys.addEventListener('click', () => {
      userEdited = false;
      const ctx = typeof getContext === 'function' ? getContext() : {};
      const meta = extractDocumentMetadata({ ...ctx, forTemplate });
      applyMeta(meta, 'Format sistem diterapkan ulang');
    });
  }

  const triggerAiScan = async (isAuto = false) => {
    const aiCfg = getActiveAiConfig();
    if (!aiCfg?.apiKey) {
      if (!isAuto && statusEl) {
        statusEl.textContent = 'API key AI belum aktif — memakai format sistem';
      }
      return;
    }
    if (activeAbort) {
      try { activeAbort.abort(); } catch {}
    }
    activeAbort = typeof AbortController !== 'undefined' ? new AbortController() : null;
    if (btnAi) btnAi.disabled = true;
    if (statusEl) statusEl.textContent = 'Memindai isi surat dengan AI...';

    try {
      const ctx = typeof getContext === 'function' ? getContext() : {};
      const meta = await enhanceDocumentMetadataWithAi({
        ...ctx,
        forTemplate,
        signal: activeAbort?.signal || null
      });
      if (disposed || !document.body.contains(rootEl)) return;
      if (isAuto && userEdited) {
        if (statusEl) statusEl.textContent = 'Editan manual dipertahankan';
        return;
      }
      applyMeta(
        meta,
        meta.scannedByAi ? 'Dipindai & dirapikan oleh AI' : 'Format sistem diterapkan (fallback AI)'
      );
    } catch {
      if (!disposed && statusEl) {
        statusEl.textContent = 'Format sistem diterapkan (AI tidak merespons)';
      }
    } finally {
      if (btnAi) btnAi.disabled = false;
    }
  };

  if (btnAi) {
    btnAi.addEventListener('click', () => triggerAiScan(false));
  }

  if (autoAiOnOpen && getActiveAiConfig()?.apiKey) {
    setTimeout(() => {
      if (!disposed && !userEdited) {
        triggerAiScan(true);
      }
    }, 60);
  }

  return () => {
    disposed = true;
    if (activeAbort) {
      try { activeAbort.abort(); } catch {}
    }
  };
}
