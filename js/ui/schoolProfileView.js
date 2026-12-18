/**
 * schoolProfileView.js - Formulir Pengaturan Profil Sekolah & Gudang Kop Surat
 * Tersimpan permanen di IndexedDB.
 */

import { store } from '../state.js';
import { DEFAULT_SCHOOL_PROFILE, getDefaultSchoolProfileForUnit, resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import { DEFAULT_KOP_DATA_URL, getDefaultKopGalleryForUnit, sanitizeSvgKopDataUrl } from '../letters/defaultKop.js';
import { processSignatureImageFile, sanitizeSignatureDataUrl } from '../letters/signatureMedia.js';
import { matchTeachersInText } from '../letters/staffDirectory.js';
import {
  LETTER_TYPE_CODES,
  LETTER_TYPE_GROUPS,
  getNumberingPatternPresets,
  getUnitAwarePrefix,
  buildOrderedNomorSurat,
  generateLetterNumber
} from '../letters/numbering.js';
import { buildSuratTugasSppdDocModel } from '../letters/templates/suratTugasSppd.js';
import { docModelToSmartPages } from './smartWordCanvas.js';
import { getStoredAuthToken, syncSimdikDirectoryCloud } from '../sync/workspaceClient.js';
import { showToast } from './notification.js';
import { uiIcon } from './icons.js';
import { smartSearchAndRank, matchesSmartQuery } from '../utils/smartSearch.js';

let activeSchoolSubTab = 'profil';
let editingSchoolUnitId = '';
let staffSearchQuery = '';
let editingStaffId = '';
let letterCodeSearchQuery = '';
let letterCodeActiveGroup = 'ALL';

function renderNumberingLivePreviewHtml({ pattern = '', schoolCode = 'SMKITA', counter = 1 } = {}) {
  const effectivePattern = String(pattern || '').trim() || `{kode}/{urut}/{jenis}.${schoolCode}/{bulanRomawi}/{tahun}`;
  const sampleTypes = [
    { code: 'PIP', label: 'PIP / Beasiswa' },
    { code: 'UND', label: 'Undangan' },
    { code: 'ST', label: 'Surat Tugas' },
    { code: 'KEU', label: 'Keuangan / BOS' }
  ];
  return sampleTypes.map(item => {
    const nomor = generateLetterNumber({
      pattern: effectivePattern,
      counter,
      typeCode: item.code,
      schoolCode
    });
    return `
      <div style="display:flex; align-items:center; justify-content:space-between; gap:8px; padding:5px 9px; background:#ffffff; border:1px solid #d1fae5; border-radius:6px;">
        <span style="font-size:11px; font-weight:700; color:#065f46;">${escapeHtml(item.code)} <span style="font-weight:500; color:#64748b;">(${escapeHtml(item.label)})</span></span>
        <code style="font-size:11px; font-weight:700; color:#0f172a; background:#f0fdf4; padding:2px 6px; border-radius:4px;">${escapeHtml(nomor)}</code>
      </div>
    `;
  }).join('');
}

function renderLetterCodeCatalogBodyHtml({
  schoolCode = 'SMKITA',
  counter = 1,
  searchQuery = '',
  activeGroup = 'ALL',
  numberingPattern = '',
  numberingPatternCustomized = false
} = {}) {
  const q = String(searchQuery || '').trim();
  const allItems = Object.values(LETTER_TYPE_CODES).filter(item => activeGroup === 'ALL' || item.group === activeGroup);
  const filtered = q
    ? smartSearchAndRank(allItems, q, item => {
        const prefix = getUnitAwarePrefix(item.code, schoolCode);
        return [
          { value: item.label || '', weight: 4.5, isPrimary: true },
          { value: `${item.code || ''} ${prefix || ''}`, weight: 4.0, isPrimary: true },
          { value: item.defaultPerihal || '', weight: 2.5 },
          { value: item.group || '', weight: 1.8 }
        ];
      }).map(x => x.item)
    : allItems;

  if (!filtered.length) {
    return `
      <div style="padding:18px; text-align:center; background:#f8fafc; border:1px dashed #cbd5e1; border-radius:8px; color:#64748b; font-size:12.5px;">
        Tidak ada kode surat yang cocok dengan pencarian "<strong>${escapeHtml(searchQuery)}</strong>".
      </div>
    `;
  }

  const orderedGroups = activeGroup === 'ALL'
    ? LETTER_TYPE_GROUPS.filter(g => filtered.some(it => it.group === g))
    : [activeGroup];
  const ungrouped = filtered.filter(it => !LETTER_TYPE_GROUPS.includes(it.group));
  if (ungrouped.length) orderedGroups.push('Lainnya');

  return orderedGroups.map(groupName => {
    const items = filtered.filter(it => (it.group || 'Lainnya') === groupName);
    if (!items.length) return '';
    return `
      <div style="margin-bottom:12px;">
        <div style="font-size:11px; font-weight:800; color:#1e40af; text-transform:uppercase; letter-spacing:0.04em; margin-bottom:6px; display:flex; align-items:center; justify-content:space-between;">
          <span>${escapeHtml(groupName)}</span>
          <span style="font-size:10.5px; font-weight:600; color:#64748b; text-transform:none;">${items.length} kode</span>
        </div>
        <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(260px, 1fr)); gap:8px;">
          ${items.map(item => {
            const prefix = getUnitAwarePrefix(item.code, schoolCode);
            const sampleNomor = buildOrderedNomorSurat({
              typeCode: item.code,
              sequenceNumber: counter,
              schoolCode,
              numberingPattern,
              numberingPatternCustomized
            });
            return `
              <div style="background:#ffffff; border:1px solid #dbeafe; border-radius:8px; padding:9px 11px; display:flex; flex-direction:column; gap:5px; transition:border-color 0.15s;">
                <div style="display:flex; align-items:center; justify-content:space-between; gap:6px;">
                  <div style="display:flex; align-items:center; gap:6px; min-width:0;">
                    <span style="display:inline-flex; align-items:center; justify-content:center; padding:2px 7px; border-radius:5px; background:#eff6ff; border:1px solid #bfdbfe; color:#1d4ed8; font-family:monospace; font-size:11.5px; font-weight:800;">${escapeHtml(item.code)}</span>
                    <span style="display:inline-flex; align-items:center; padding:2px 6px; border-radius:5px; background:#f1f5f9; color:#334155; font-family:monospace; font-size:10.5px; font-weight:700;" title="Kode Klasifikasi Arsip">Klas. ${escapeHtml(prefix)}</span>
                  </div>
                  <button type="button" class="btn-copy-sample-nomor" data-copy-sample-nomor="${escapeHtml(sampleNomor)}" title="Salin contoh nomor surat ${escapeHtml(item.code)}" style="border:1px solid #cbd5e1; background:#f8fafc; color:#334155; border-radius:5px; padding:2px 7px; font-size:10.5px; font-weight:600; cursor:pointer; display:inline-flex; align-items:center; gap:3px;">
                    ${uiIcon('copy', 11)}<span>Salin</span>
                  </button>
                </div>
                <div style="font-size:12px; font-weight:700; color:#0f172a; line-height:1.35;">${escapeHtml(item.label.replace(/\s*\([^)]+\)$/, ''))}</div>
                <div style="font-size:11px; color:#64748b; line-height:1.35;">Perihal: ${escapeHtml(item.defaultPerihal)}</div>
                <div style="font-family:monospace; font-size:11px; font-weight:700; color:#047857; background:#f0fdf4; border:1px solid #dcfce7; border-radius:5px; padding:3px 7px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">
                  ${escapeHtml(sampleNomor)}
                </div>
              </div>
            `;
          }).join('')}
        </div>
      </div>
    `;
  }).join('');
}

function renderDigitalSignatureCardHtml({
  kind = 'principal',
  unitId,
  badgeTitle,
  subtitle,
  signerName,
  sigUrl,
  noteHtml = '',
  cleanDefault = true
}) {
  const isSmpUnit = unitId === 'smp';
  const idPrefix = kind === 'adminFinance' ? 'admin-sig' : 'principal-sig';
  const defaultNote = `Otomatis muncul di halaman detil Scan QR untuk surat unit <strong>${isSmpUnit ? 'SMP' : 'SMK'}</strong>.`;
  return `
    <div class="sig-upload-box" data-sig-kind="${kind}" data-sig-unit="${unitId}">
      <div class="sig-upload-header">
        <div>
          <div class="sig-upload-title">
            ${uiIcon('shieldCheck', 14)}
            <span>${escapeHtml(badgeTitle)}</span>
          </div>
          <div class="sig-upload-subtitle">${subtitle}</div>
        </div>
        <span class="status-chip ${sigUrl ? 'status-chip-green' : 'status-chip-amber'}" style="font-size: 11px; font-weight: 700; flex-shrink: 0;">
          ${sigUrl ? `${uiIcon('check', 11)}<span>Tersimpan Permanen</span>` : 'Belum Diunggah'}
        </span>
      </div>

      <div class="sig-upload-body">
        <div class="sig-preview-stage">
          ${sigUrl
            ? `<img id="preview-${idPrefix}-${unitId}" src="${sigUrl}" alt="Tanda Tangan Digital ${escapeHtml(badgeTitle)}" class="sig-preview-img">`
            : `<div class="sig-preview-empty">Belum ada gambar TTD ${isSmpUnit ? 'SMP' : 'SMK'}</div>`}
          <div class="sig-preview-caption">${escapeHtml(signerName)}</div>
        </div>

        <div class="sig-upload-controls">
          <input type="file" id="input-${idPrefix}-file-${unitId}" accept="image/png,image/jpeg,image/webp,image/svg+xml" style="display:none;">
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
            <button type="button" id="btn-upload-${idPrefix}-${unitId}" class="btn btn-sm ${isSmpUnit ? 'btn-secondary' : 'btn-primary'}" ${isSmpUnit ? 'style="background:#0f766e;color:#fff;border-color:#0f766e;"' : ''}>
              ${uiIcon('upload', 13)}
              <span>${sigUrl ? 'Ganti Gambar TTD' : 'Upload Gambar TTD'}</span>
            </button>
            ${sigUrl ? `
              <button type="button" id="btn-remove-${idPrefix}-${unitId}" class="btn btn-sm btn-secondary" style="border-color:#fca5a5; color:#b91c1c;">
                ${uiIcon('trash', 13)}
                <span>Hapus TTD</span>
              </button>
            ` : ''}
          </div>
          <label class="sig-clean-bg-toggle">
            <input type="checkbox" id="chk-${idPrefix}-clean-${unitId}" ${cleanDefault ? 'checked' : ''}>
            <span>Hapus latar putih otomatis (transparan PNG)</span>
          </label>
          <div style="font-size: 11px; color: #64748b; line-height: 1.45;">
            ${noteHtml || defaultNote}
          </div>
        </div>
      </div>
    </div>
  `;
}

const SVG_LAYERS = (size = 24) => uiIcon('layers', size);
const SVG_BLDG_15 = uiIcon('building', 15);
const SVG_INST_15 = uiIcon('institution', 15);
const SVG_PHONE_15 = uiIcon('phone', 15);
const SVG_USER_15 = uiIcon('user', 15);
const SVG_HASH_15 = uiIcon('hash', 15);
const SVG_BARCODE_15 = uiIcon('barcode', 15);
const SVG_AWARD_15 = uiIcon('award', 15);
const SVG_DOC_15 = uiIcon('docClean', 15);
const SVG_CAP_15 = uiIcon('school', 15);
const SVG_PIN_15 = uiIcon('pin', 15);
const SVG_MAIL_15 = uiIcon('mail', 15);
const SVG_GLOBE_16 = uiIcon('globe', 16);
const SVG_STAR_15 = uiIcon('star', 15);
const SVG_IMAGE_15 = uiIcon('gallery', 15);
const SVG_GEAR_15 = uiIcon('settings', 15);

function iconInput({ label, name, value, icon, type = 'text', placeholder = '', full = false }) {
  return `
    <div class="form-group" style="margin-bottom: 0; ${full ? 'grid-column: 1 / -1;' : ''}">
      <label style="font-size: 12px; font-weight: 600; color: #334155; margin-bottom: 5px; display: block;">${label}</label>
      <div class="icon-input-wrap">
        <span class="icon-input-leading">${icon}</span>
        <input type="${type}" name="${name}" class="icon-input-control" value="${escapeHtml(value || '')}" placeholder="${escapeHtml(placeholder)}">
      </div>
    </div>
  `;
}

function iconSelect({ label, name, value, icon, options }) {
  const hasCurrent = options.some(opt => opt === value);
  const allOptions = hasCurrent || !value ? options : [value, ...options];
  return `
    <div class="form-group" style="margin-bottom: 0;">
      <label style="font-size: 12px; font-weight: 600; color: #334155; margin-bottom: 5px; display: block;">${label}</label>
      <div class="icon-input-wrap">
        <span class="icon-input-leading">${icon}</span>
        <select name="${name}" class="icon-input-control" style="cursor: pointer;">
          ${allOptions.map(opt => `<option value="${escapeHtml(opt)}" ${opt === value ? 'selected' : ''}>${escapeHtml(opt)}</option>`).join('')}
        </select>
      </div>
    </div>
  `;
}

export function renderSchoolProfileView(container) {
  if (!container) return;

  const rootSchool = store.getState().schoolProfile || DEFAULT_SCHOOL_PROFILE;
  if (!editingSchoolUnitId) {
    editingSchoolUnitId = store.getActiveUnitId() === 'smp' ? 'smp' : 'smk';
  }
  const activeUnitId = editingSchoolUnitId === 'smp' ? 'smp' : 'smk';
  const unitDefault = getDefaultSchoolProfileForUnit(activeUnitId);
  const kopGallery = store.getKopGallery();
  const school = resolveSchoolProfileForUnit(activeUnitId, rootSchool, kopGallery);
  const smkSchool = resolveSchoolProfileForUnit('smk', rootSchool, kopGallery);
  const smpSchool = resolveSchoolProfileForUnit('smp', rootSchool, kopGallery);
  const isSmp = activeUnitId === 'smp';
  const activeKopUrl = sanitizeSvgKopDataUrl(
    school.kopImage || getDefaultKopGalleryForUnit(activeUnitId)[0]?.dataUrl || DEFAULT_KOP_DATA_URL
  );
  const smkSigUrl = sanitizeSignatureDataUrl(smkSchool.principalSignatureImage || '');
  const smpSigUrl = sanitizeSignatureDataUrl(smpSchool.principalSignatureImage || '');
  const smkAdminSigUrl = sanitizeSignatureDataUrl(smkSchool.adminFinanceSignatureImage || '');
  const smpAdminSigUrl = sanitizeSignatureDataUrl(smpSchool.adminFinanceSignatureImage || '');

  const accreditationOptions = [
    'Swasta / Akreditasi B',
    'Swasta / Akreditasi A',
    'Swasta / Akreditasi C',
    'Negeri / Akreditasi A',
    'Negeri / Akreditasi B'
  ];
  const educationOptions = [
    'SMK (Sekolah Menengah Kejuruan)',
    'SMA (Sekolah Menengah Atas)',
    'MA (Madrasah Aliyah)',
    'SMP (Sekolah Menengah Pertama)'
  ];

  const isVisibleForTab = (tabsCsv) => {
    const allowed = tabsCsv.split(' ');
    return allowed.includes(activeSchoolSubTab) ? '' : 'hidden';
  };
  const staffList = store.getStaffDirectory();
  const filteredStaff = (() => {
    const q = staffSearchQuery.trim();
    if (!q) return staffList;
    const smartRes = matchTeachersInText(q, staffList, { includeAmbiguous: true });
    const smartIds = new Set(smartRes.matches.map(m => m.teacher.id));
    smartRes.ambiguousGroups.forEach(g => g.candidates.forEach(c => smartIds.add(c.id)));
    return staffList.filter(t =>
      smartIds.has(t.id)
      || matchesSmartQuery([
        { value: t.name || '', weight: 4.5, isPrimary: true },
        { value: t.role || '', weight: 2.4 },
        { value: t.unitHint || '', weight: 1.8 }
      ], q) > 0
    );
  })();
  const activeSchoolCode = String(school.schoolCode || unitDefault.schoolCode || (isSmp ? 'SMPITA' : 'SMKITA')).toUpperCase();
  const nextCounter = Math.max(1, Number(store.getState().lastLetterNumber || school.lastLetterNumber || 0) + 1);
  const activeNumberingPattern = school.numberingPattern || unitDefault.numberingPattern || `{kode}/{urut}/{jenis}.${activeSchoolCode}/{bulanRomawi}/{tahun}`;
  const patternPresets = getNumberingPatternPresets(activeSchoolCode);
  const totalTypeCodesCount = Object.keys(LETTER_TYPE_CODES).length;

  container.innerHTML = `
    <div class="view-atmosphere">
      <div class="view-shell school-profile-container">

        <!-- HEADER -->
        <div class="view-page-header" style="margin-bottom: 16px;">
          <div class="view-header-lead" style="align-items: center;">
            <div class="view-header-badge">${SVG_LAYERS(24)}</div>
            <div>
              <h2 class="view-title">Profil Sekolah &amp; Pengaturan Kop Surat</h2>
              <p class="view-subtitle">
                Kelola identitas sekolah, instansi pembina, kontak, pejabat, serta format dan tampilan kop surat yang digunakan pada seluruh dokumen dan surat.
              </p>
            </div>
          </div>
        </div>

        <!-- PENGALIH UNIT EDIT PROFIL (SMK & SMP TERPADU) -->
        <div class="school-unit-editor-bar">
          <div style="font-size:12.5px; color:#334155; font-weight:600; display:flex; align-items:center; gap:7px;">
            ${SVG_CAP_15}
            <span>Unit Sekolah yang Diedit (Identitas, TU &amp; Kop):</span>
          </div>
          <div class="school-unit-pills">
            <button type="button" class="school-unit-pill ${!isSmp ? 'is-active' : ''}" data-edit-school-unit="smk">
              🏫 SMK IT Al-Hawari (${escapeHtml(smkSchool.principalName)})
            </button>
            <button type="button" class="school-unit-pill is-smp ${isSmp ? 'is-active' : ''}" data-edit-school-unit="smp">
              🏫 SMP IT Al-Hawari - Cibiuk (${escapeHtml(smpSchool.principalName)})
            </button>
          </div>
        </div>

        <!-- SUB-TAB PILLS -->
        <div class="filter-pills-bar" style="justify-content: flex-start; margin-bottom: 18px;">
          <button type="button" class="pill-tab btn-school-subtab ${activeSchoolSubTab === 'profil' ? 'active' : ''}" data-subtab="profil">
            ${SVG_BLDG_15} <span>Profil Sekolah</span>
          </button>
          <button type="button" class="pill-tab btn-school-subtab ${activeSchoolSubTab === 'instansi' ? 'active' : ''}" data-subtab="instansi">
            ${SVG_INST_15} <span>Instansi Pembina</span>
          </button>
          <button type="button" class="pill-tab btn-school-subtab ${activeSchoolSubTab === 'kontak' ? 'active' : ''}" data-subtab="kontak">
            ${SVG_PHONE_15} <span>Kontak &amp; Alamat</span>
          </button>
          <button type="button" class="pill-tab btn-school-subtab ${activeSchoolSubTab === 'pejabat' ? 'active' : ''}" data-subtab="pejabat">
            ${SVG_USER_15} <span>Pejabat Penandatangan</span>
          </button>
          <button type="button" class="pill-tab btn-school-subtab ${activeSchoolSubTab === 'guru' ? 'active' : ''}" data-subtab="guru">
            ${uiIcon('users', 15)} <span>Data Guru (${staffList.length})</span>
          </button>
          <button type="button" class="pill-tab btn-school-subtab ${activeSchoolSubTab === 'penomoran' ? 'active' : ''}" data-subtab="penomoran">
            ${SVG_HASH_15} <span>Format Penomoran</span>
          </button>
        </div>

        <!-- PANEL DATA GURU & PTK -->
        <div id="staff-directory-panel" class="${activeSchoolSubTab === 'guru' ? '' : 'hidden'}">
          <div class="ui-card" style="padding: 18px 20px; margin-bottom: 18px;">
            <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:flex-start; gap:12px; margin-bottom:14px;">
              <div>
                <h3 style="font-size:16px; font-weight:800; color:#0f172a; margin:0 0 4px 0; display:flex; align-items:center; gap:8px;">
                  <span style="color:#2563EB; display:inline-flex;">${uiIcon('users', 18)}</span>
                  <span>Direktori Resmi Data Guru &amp; Kepala Sekolah (${staffList.length} Orang)</span>
                </h3>
                <p style="font-size:12.5px; color:#475569; margin:0; line-height:1.5;">
                  Seluruh nama guru di bawah ini otomatis dibaca oleh <strong>AI Asisten</strong> &amp; <strong>Copilot</strong>. Menyebut nama panggilan/sepotong (mis. <em>"pak cecep"</em>, <em>"bu yola"</em>, atau <em>"taofik"</em>) otomatis dilengkapi gelar resminya.
                </p>
              </div>
              <div style="display:flex; gap:8px; flex-wrap:wrap;">
                <button type="button" id="btn-sync-staff-simdik" class="btn btn-sm btn-primary" title="Tarik daftar guru, NIP, &amp; wali kelas terbaru langsung dari API Core SIMDIK">
                  ${uiIcon('refresh', 13)} <span>Sinkronkan Live dari SIMDIK</span>
                </button>
                <button type="button" id="btn-reset-staff-default" class="btn btn-sm btn-secondary">
                  ${uiIcon('reset', 13)} <span>Reset ke Daftar Awal (27)</span>
                </button>
              </div>
            </div>

            <!-- Form Tambah / Cari Guru -->
            <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(185px, 1fr)); gap:10px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:12px; margin-bottom:14px;">
              <div>
                <label style="font-size:11.5px; font-weight:700; color:#334155; display:block; margin-bottom:4px;">Nama Lengkap &amp; Gelar *</label>
                <input type="text" id="input-new-staff-name" class="form-input" placeholder="Mis. Ahmad Fauzi, S.Pd." style="height:36px;" />
              </div>
              <div>
                <label style="font-size:11.5px; font-weight:700; color:#334155; display:block; margin-bottom:4px;">NIP / NUPTK (Opsional)</label>
                <input type="text" id="input-new-staff-nip" class="form-input" placeholder="Mis. 198706175288" style="height:36px;" />
              </div>
              <div>
                <label style="font-size:11.5px; font-weight:700; color:#334155; display:block; margin-bottom:4px;">Jabatan</label>
                <input type="text" id="input-new-staff-role" class="form-input" value="Guru" placeholder="Guru / Kepala Sekolah" style="height:36px;" />
              </div>
              <div>
                <label style="font-size:11.5px; font-weight:700; color:#334155; display:block; margin-bottom:4px;">Unit Tugas</label>
                <select id="select-new-staff-unit" class="form-input" style="height:36px;">
                  <option value="yayasan">Yayasan (SMP &amp; SMK)</option>
                  <option value="smk">SMK IT Al-Hawari</option>
                  <option value="smp">SMP IT Al-Hawari</option>
                </select>
              </div>
              <div style="display:flex; align-items:flex-end;">
                <button type="button" id="btn-add-staff-member" class="btn btn-primary" style="width:100%; height:36px;">
                  ${uiIcon('plus', 14)} <span>Tambah Guru</span>
                </button>
              </div>
            </div>

            <!-- Pencarian -->
            <div style="display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; gap:10px; margin-bottom:12px;">
              <div style="flex:1; min-width:220px; position:relative;">
                <input type="search" id="input-search-staff" class="form-input" value="${escapeHtml(staffSearchQuery)}" placeholder="Cari guru (bisa ketik panggilan/potongan nama mis. 'arkan', 'desy', 'taofik')..." style="height:38px;" />
              </div>
              <span style="font-size:12px; color:#64748b; font-weight:600;">Menampilkan ${filteredStaff.length} dari ${staffList.length} guru</span>
            </div>

            <!-- Tabel Data Guru -->
            <div class="responsive-table-wrap">
              <table class="enterprise-table responsive-data-table">
                <thead>
                  <tr>
                    <th style="width:54px;">No</th>
                    <th>Nama Lengkap &amp; Gelar</th>
                    <th style="width:185px;">Jabatan</th>
                    <th style="width:120px;">Unit</th>
                    <th style="width:320px; min-width:305px; text-align:right;">Aksi Cepat</th>
                  </tr>
                </thead>
                <tbody>
                  ${filteredStaff.length === 0 ? `
                    <tr><td colspan="5" style="text-align:center; padding:24px; color:#64748b;">Tidak ada guru yang cocok dengan pencarian "${escapeHtml(staffSearchQuery)}".</td></tr>
                  ` : filteredStaff.map((t, idx) => {
                    const isEditing = editingStaffId === t.id;
                    const unitBadge = t.unitHint === 'smp'
                      ? '<span class="status-chip status-chip-blue" style="font-size:10.5px;">SMP</span>'
                      : t.unitHint === 'smk'
                      ? '<span class="status-chip status-chip-green" style="font-size:10.5px;">SMK</span>'
                      : '<span class="status-chip" style="font-size:10.5px;background:#f1f5f9;color:#475569;border:1px solid #cbd5e1;">Yayasan</span>';
                    return `
                      <tr data-staff-row="${escapeHtml(t.id)}">
                        <td data-label="No" style="font-weight:700; color:#64748b;">${idx + 1}</td>
                        <td data-label="Nama">
                          ${isEditing
                            ? `<div style="display:grid;gap:4px;">
                                 <input type="text" class="form-input staff-edit-name-input" data-id="${escapeHtml(t.id)}" value="${escapeHtml(t.name)}" style="height:32px; font-size:12.5px;" placeholder="Nama Lengkap" />
                                 <input type="text" class="form-input staff-edit-nip-input" data-id="${escapeHtml(t.id)}" value="${escapeHtml(t.nip || '')}" style="height:28px; font-size:11.5px;" placeholder="NIP / NUPTK (opsional)" />
                               </div>`
                            : `<div>
                                 <strong style="color:#0f172a; font-size:13px;">${escapeHtml(t.name)}</strong>
                                 ${t.nip ? `<div style="font-size:11px;color:#64748b;font-family:Consolas,monospace;">NIP: ${escapeHtml(t.nip)}</div>` : ''}
                               </div>`
                          }
                        </td>
                        <td data-label="Jabatan">
                          ${isEditing
                            ? `<input type="text" class="form-input staff-edit-role-input" data-id="${escapeHtml(t.id)}" value="${escapeHtml(t.role)}" style="height:32px; font-size:12.5px;" />`
                            : `<span style="color:#334155; font-size:12.5px;">${escapeHtml(t.role)}</span>`
                          }
                        </td>
                        <td data-label="Unit">${unitBadge}</td>
                        <td data-label="Aksi" style="text-align:right; white-space:nowrap;">
                          <div style="display:inline-flex; flex-wrap:nowrap; gap:5px; justify-content:flex-end; align-items:center;">
                            ${isEditing ? `
                              <button type="button" class="btn btn-sm btn-primary btn-save-staff-edit" data-id="${escapeHtml(t.id)}">Simpan</button>
                              <button type="button" class="btn btn-sm btn-secondary btn-cancel-staff-edit">Batal</button>
                            ` : `
                              <button type="button" class="btn btn-sm btn-primary btn-quick-st-teacher" data-id="${escapeHtml(t.id)}" title="Langsung buat Surat Tugas untuk guru ini">+ Surat Tugas</button>
                              <button type="button" class="btn btn-sm btn-secondary btn-quick-ai-teacher" data-id="${escapeHtml(t.id)}" title="Buat surat atau cek via AI Asisten">✨ Surat AI</button>
                              <button type="button" class="btn btn-sm btn-secondary btn-edit-staff" data-id="${escapeHtml(t.id)}" title="Ubah nama/jabatan">✎</button>
                              <button type="button" class="btn btn-sm btn-danger btn-del-staff" data-id="${escapeHtml(t.id)}" title="Hapus guru">🗑</button>
                            `}
                          </div>
                        </td>
                      </tr>
                    `;
                  }).join('')}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        <form id="form-school-profile" class="${activeSchoolSubTab === 'guru' ? 'hidden' : ''}">
          <div class="school-two-col">

            <!-- KOLOM KIRI: FORM DATA SEKOLAH -->
            <div style="display: flex; flex-direction: column; gap: 16px; min-width: 0;">

              <!-- KARTU 1: IDENTITAS SEKOLAH -->
              <div class="ui-card school-subtab-card ${isVisibleForTab('profil')}" data-subtabs="profil" style="padding: 18px 20px;">
                <h3 style="font-size: 16px; font-weight: 700; color: #0f172a; display: flex; align-items: center; gap: 8px; margin: 0 0 14px 0;">
                  <span style="color: #2563EB; display: inline-flex;">${SVG_INST_15}</span>
                  <span>Identitas Sekolah</span>
                </h3>

                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 12px 14px;">
                  ${iconInput({ label: 'Nama Resmi Sekolah *', name: 'schoolName', value: school.schoolName || unitDefault.schoolName, icon: SVG_BLDG_15 })}
                  ${iconInput({ label: 'NPSN', name: 'npsn', value: school.npsn || unitDefault.npsn, icon: SVG_BARCODE_15 })}
                  ${iconInput({ label: 'Dinas Pendidikan', name: 'department', value: school.department || unitDefault.department, icon: SVG_LAYERS(15) })}
                  ${iconSelect({ label: 'Status &amp; Akreditasi', name: 'accreditation', value: school.accreditation || unitDefault.accreditation, icon: SVG_AWARD_15, options: accreditationOptions })}
                  ${iconInput({ label: 'SK Operasional &amp; Tanggal', name: 'skOperasional', value: school.skOperasional || unitDefault.skOperasional, icon: SVG_DOC_15 })}
                  ${iconSelect({ label: 'Jenjang Pendidikan', name: 'educationLevel', value: school.educationLevel || unitDefault.educationLevel, icon: SVG_CAP_15, options: educationOptions })}
                </div>

                <!-- KOMPETENSI KEAHLIAN / JENJANG UNIT -->
                <div style="background: #f0fdf4; border: 1px solid #bbf7d0; border-radius: 10px; padding: 12px 16px; margin-top: 16px;">
                  <div style="font-size: 13px; font-weight: 700; color: #166534; display: flex; align-items: center; gap: 6px; margin-bottom: 6px;">
                    ${SVG_STAR_15}
                    <span style="color: #cbd5e1;">|</span>
                    <span>${isSmp ? 'Program &amp; Rombel Resmi (SMP IT Al-Hawari - Cibiuk)' : 'Kompetensi Keahlian (Jurusan Resmi SMK IT Al-Hawari)'}</span>
                  </div>
                  ${isSmp ? `
                    <ul style="margin: 0 0 0 18px; padding: 0; font-size: 12.5px; color: #1e293b; line-height: 1.65;">
                      <li><strong>Jenjang SMP (Kelas VII – IX)</strong> <span style="color: #15803d;">•</span> <span style="color: #475569;">Kurikulum Nasional terintegrasi pembiasaan nilai-nilai Islam &amp; tahfiz</span></li>
                      <li><strong>Administrasi &amp; NPSN 20279898</strong> <span style="color: #15803d;">•</span> <span style="color: #475569;">SK Operasional 425.11/794-DISDIK (16 Mei 2019), Yayasan Nunuk Kartini Al-Irsyad (NPYP AA2743)</span></li>
                    </ul>
                  ` : `
                    <ul style="margin: 0 0 0 18px; padding: 0; font-size: 12.5px; color: #1e293b; line-height: 1.65;">
                      <li><strong>Desain Komunikasi Visual (DKV) / Multimedia (MM)</strong> <span style="color: #15803d;">•</span> <span style="color: #475569;">Desain Grafis, Ilustrasi, Fotografi, Videografi, Media Digital</span></li>
                      <li><strong>Agribisnis Tanaman Pangan dan Hortikultura (ATPH)</strong> <span style="color: #15803d;">•</span> <span style="color: #475569;">Budi Daya Pangan, Sayuran, Hortikultura Modern</span></li>
                      <li><strong>Desain Pemodelan dan Informasi Bangunan (DPIB)</strong> <span style="color: #15803d;">•</span> <span style="color: #475569;">Gambar Konstruksi, Arsitektur, RAB Bangunan</span></li>
                    </ul>
                  `}
                </div>
              </div>

              <!-- KARTU 2: ALAMAT & KONTAK SEKOLAH -->
              <div class="ui-card school-subtab-card ${isVisibleForTab('profil kontak')}" data-subtabs="profil kontak" style="padding: 18px 20px;">
                <h3 style="font-size: 16px; font-weight: 700; color: #0f172a; display: flex; align-items: center; gap: 8px; margin: 0 0 14px 0;">
                  <span style="color: #2563EB; display: inline-flex;">${SVG_GLOBE_16}</span>
                  <span>Alamat &amp; Kontak Sekolah</span>
                </h3>

                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 12px 14px;">
                  ${iconInput({ label: 'Alamat Lengkap', name: 'address', value: school.address || unitDefault.address, icon: SVG_PIN_15, full: true })}
                  ${iconInput({ label: 'Kota / Kabupaten', name: 'city', value: school.city || unitDefault.city, icon: SVG_BLDG_15 })}
                  ${iconInput({ label: 'Kode Pos', name: 'postalCode', value: school.postalCode || unitDefault.postalCode, icon: SVG_HASH_15 })}
                </div>

                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr)); gap: 12px 14px; margin-top: 12px;">
                  ${iconInput({ label: 'No. Telepon / WhatsApp', name: 'phone', value: school.phone || unitDefault.phone, icon: SVG_PHONE_15 })}
                  ${iconInput({ label: 'Email Resmi', name: 'email', value: school.email || unitDefault.email, icon: SVG_MAIL_15, type: 'email' })}
                  ${iconInput({ label: 'Website', name: 'website', value: school.website || unitDefault.website, icon: SVG_GLOBE_16 })}
                </div>
              </div>

              <!-- KARTU 3: INSTANSI PEMBINA & YAYASAN -->
              <div class="ui-card school-subtab-card ${isVisibleForTab('instansi')}" data-subtabs="instansi" style="padding: 18px 20px;">
                <h3 style="font-size: 16px; font-weight: 700; color: #0f172a; display: flex; align-items: center; gap: 8px; margin: 0 0 14px 0;">
                  <span style="color: #2563EB; display: inline-flex;">${SVG_INST_15}</span>
                  <span>Instansi Pembina &amp; Yayasan Naungan</span>
                </h3>

                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 12px 14px;">
                  ${iconInput({ label: 'Pemerintah Daerah / Naungan', name: 'government', value: school.government || unitDefault.government, icon: SVG_INST_15 })}
                  ${iconInput({ label: 'Yayasan Penyelenggara', name: 'foundation', value: school.foundation || unitDefault.foundation, icon: SVG_AWARD_15 })}
                  ${iconInput({ label: 'Cabang Dinas / Kecamatan (Opsional)', name: 'subOffice', value: school.subOffice ?? unitDefault.subOffice, icon: SVG_LAYERS(15) })}
                  ${iconInput({ label: 'Provinsi', name: 'province', value: school.province || unitDefault.province, icon: SVG_PIN_15 })}
                </div>
              </div>

              <!-- KARTU 4: PEJABAT PENANDATANGAN -->
              <div class="ui-card school-subtab-card ${isVisibleForTab('pejabat')}" data-subtabs="pejabat" style="padding: 18px 20px;">
                <h3 style="font-size: 16px; font-weight: 700; color: #0f172a; display: flex; align-items: center; gap: 8px; margin: 0 0 14px 0;">
                  <span style="color: #2563EB; display: inline-flex;">${SVG_USER_15}</span>
                  <span>Pejabat Penandatangan &amp; Pengesahan (Kepala Sekolah &amp; TU)</span>
                </h3>

                <div style="font-size: 12px; font-weight: 700; color: #15803d; margin-bottom: 8px; text-transform: uppercase; letter-spacing: 0.03em;">1. Kepala Sekolah</div>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 12px 14px; margin-bottom: 14px;">
                  ${iconInput({ label: 'Nama Lengkap &amp; Gelar', name: 'principalName', value: school.principalName || unitDefault.principalName, icon: SVG_USER_15 })}
                  ${iconInput({ label: "NIP / NUPTK (Isi '-' jika swasta)", name: 'principalNip', value: school.principalNip || '-', icon: SVG_BARCODE_15 })}
                  ${iconInput({ label: 'Pangkat / Keterangan', name: 'principalRank', value: school.principalRank || unitDefault.principalRank, icon: SVG_AWARD_15 })}
                  ${iconInput({ label: 'Jabatan Resmi', name: 'principalTitle', value: school.principalTitle || unitDefault.principalTitle, icon: SVG_CAP_15 })}
                </div>

                <!-- PENGATURAN TANDA TANGAN DIGITAL KEPALA SEKOLAH (SMK & SMP) -->
                <div class="dual-sig-grid">
                  ${renderDigitalSignatureCardHtml({
                    kind: 'principal',
                    unitId: 'smk',
                    badgeTitle: '1. TTD Digital Kepala Sekolah SMK IT Al-Hawari',
                    subtitle: 'Tersimpan permanen &amp; tampil di halaman detil Scan QR untuk seluruh surat resmi unit <strong>SMK</strong>.',
                    signerName: smkSchool.principalName || 'Dian Nurhamdani, S.Pd.',
                    sigUrl: smkSigUrl
                  })}
                  ${renderDigitalSignatureCardHtml({
                    kind: 'principal',
                    unitId: 'smp',
                    badgeTitle: '2. TTD Digital Kepala Sekolah SMP IT Al-Hawari',
                    subtitle: 'Tersimpan permanen &amp; tampil di halaman detil Scan QR untuk seluruh surat resmi unit <strong>SMP</strong>.',
                    signerName: smpSchool.principalName || 'Yangyang Budiman, S.Pd.',
                    sigUrl: smpSigUrl
                  })}
                </div>

                <div style="border-top: 1px dashed #e2e8f0; padding-top: 14px; font-size: 12px; font-weight: 700; color: #0369a1; margin-bottom: 8px; text-transform: uppercase; letter-spacing: 0.03em;">2. Tata Usaha (TU) &amp; Administrasi Keuangan (TTD Sebelah Kiri)</div>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 12px 14px; margin-bottom: 14px;">
                  ${iconInput({ label: 'Nama Kepala / Staf TU', name: 'tuName', value: school.tuName || unitDefault.tuName, icon: SVG_USER_15 })}
                  ${iconInput({ label: "NIP / NUPTK TU (Isi '-' jika swasta)", name: 'tuNip', value: school.tuNip || '-', icon: SVG_BARCODE_15 })}
                  ${iconInput({ label: 'Keterangan Unit TU', name: 'tuRank', value: school.tuRank || unitDefault.tuRank, icon: SVG_AWARD_15 })}
                  ${iconInput({ label: 'Jabatan Resmi TU', name: 'tuTitle', value: school.tuTitle || unitDefault.tuTitle, icon: SVG_CAP_15 })}
                  ${iconInput({ label: 'Salam Pembuka Kiri (mis. Hormat kami)', name: 'adminFinanceLead', value: school.adminFinanceLead || unitDefault.adminFinanceLead || 'Hormat kami', icon: SVG_DOC_15 })}
                  ${iconInput({ label: 'Jabatan Administrasi Keuangan', name: 'adminFinanceTitle', value: school.adminFinanceTitle || unitDefault.adminFinanceTitle || 'Bagian Administrasi', icon: SVG_CAP_15 })}
                  ${iconInput({ label: 'Nama Penanda Tangan Admin Keuangan', name: 'adminFinanceName', value: school.adminFinanceName || unitDefault.adminFinanceName || school.tuName || '', icon: SVG_USER_15, full: true })}
                </div>

                <!-- TTD DIGITAL ADMINISTRASI KEUANGAN (SMK & SMP) -->
                <div class="dual-sig-grid">
                  ${renderDigitalSignatureCardHtml({
                    kind: 'adminFinance',
                    unitId: 'smk',
                    badgeTitle: '1. TTD Digital Administrasi Keuangan SMK',
                    subtitle: 'Tanda tangan basah digital untuk ditempel langsung di sebelah kiri tanda tangan Kepala Sekolah (Mail Merge / Tagihan SMK).',
                    signerName: smkSchool.adminFinanceName || smkSchool.tuName || 'Tanti Nurkomalasari, S.Pd',
                    sigUrl: smkAdminSigUrl,
                    noteHtml: 'Ditempel langsung di sisi kiri surat resmi/tagihan unit <strong>SMK</strong> (bisa diaktifkan/dinonaktifkan per surat).'
                  })}
                  ${renderDigitalSignatureCardHtml({
                    kind: 'adminFinance',
                    unitId: 'smp',
                    badgeTitle: '2. TTD Digital Administrasi Keuangan SMP',
                    subtitle: 'Tanda tangan basah digital untuk ditempel langsung di sebelah kiri tanda tangan Kepala Sekolah (Mail Merge / Tagihan SMP).',
                    signerName: smpSchool.adminFinanceName || smpSchool.tuName || 'Yoga Yudistira',
                    sigUrl: smpAdminSigUrl,
                    noteHtml: 'Ditempel langsung di sisi kiri surat resmi/tagihan unit <strong>SMP</strong> (bisa diaktifkan/dinonaktifkan per surat).'
                  })}
                </div>
              </div>

              <!-- KARTU 5: POLA PENOMORAN & KODE JENIS SURAT -->
              <div class="ui-card school-subtab-card ${isVisibleForTab('penomoran')}" data-subtabs="penomoran" style="padding: 18px 20px;">
                <div style="display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; gap:8px; margin-bottom:14px;">
                  <h3 style="font-size: 16px; font-weight: 700; color: #0f172a; display: flex; align-items: center; gap: 8px; margin: 0;">
                    <span style="color: #2563EB; display: inline-flex;">${SVG_HASH_15}</span>
                    <span>Format Penomoran &amp; Kode Jenis Surat</span>
                  </h3>
                  <span style="font-size:11px; font-weight:700; color:#1d4ed8; background:#eff6ff; border:1px solid #bfdbfe; padding:3px 9px; border-radius:999px;">
                    ${totalTypeCodesCount} Kode Jenis Baku • Unit ${escapeHtml(activeSchoolCode)}
                  </span>
                </div>

                ${iconInput({ label: 'Pola Format Nomor Surat Otomatis', name: 'numberingPattern', value: activeNumberingPattern, icon: SVG_HASH_15, full: true })}
                <div style="font-size: 11.5px; color: #64748b; margin-top: 6px; line-height: 1.5;">
                  Placeholder tersedia: <code>{urut}</code>, <code>{kode}</code>, <code>{jenis}</code>, <code>{school}</code>, <code>{bulanRomawi}</code>, <code>{bulan}</code>, <code>{tahun}</code>
                </div>

                <!-- PRESET POLA CEPAT -->
                <div style="margin-top: 12px;">
                  <div style="font-size: 11.5px; font-weight: 700; color: #334155; margin-bottom: 6px;">Preset Pola Penomoran (Klik untuk Terapkan):</div>
                  <div style="display:flex; flex-wrap:wrap; gap:6px;">
                    ${patternPresets.map(p => {
                      const isCurrent = activeNumberingPattern.trim() === p.pattern;
                      return `
                        <button type="button" class="btn btn-sm ${isCurrent ? 'btn-primary' : 'btn-secondary'}" data-apply-numbering-preset="${escapeHtml(p.pattern)}" title="${escapeHtml(p.description)}" style="font-size:11.5px; padding:5px 10px;">
                          ${escapeHtml(p.label)}
                        </button>
                      `;
                    }).join('')}
                  </div>
                </div>

                <!-- PRATINJAU LANGSUNG -->
                <div style="margin-top: 12px; background: #f0fdf4; border: 1px solid #bbf7d0; border-radius: 8px; padding: 10px 12px;">
                  <div style="font-size: 11.5px; font-weight: 800; color: #166534; margin-bottom: 7px; display:flex; align-items:center; justify-content:space-between; gap:8px;">
                    <span>Pratinjau Hasil Penomoran Otomatis (Unit ${escapeHtml(activeSchoolCode)})</span>
                    <span style="font-weight:600; color:#15803d;">Urut #${String(nextCounter).padStart(3, '0')}</span>
                  </div>
                  <div id="numbering-pattern-live-preview" style="display:grid; grid-template-columns:repeat(auto-fit, minmax(240px, 1fr)); gap:6px;">
                    ${renderNumberingLivePreviewHtml({ pattern: activeNumberingPattern, schoolCode: activeSchoolCode, counter: nextCounter })}
                  </div>
                </div>

                <!-- KATALOG LENGKAP KODE JENIS SURAT -->
                <div style="margin-top: 14px; background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 9px; padding: 12px 14px;">
                  <div style="display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; gap:8px; margin-bottom:10px;">
                    <div>
                      <div style="font-size: 13px; font-weight: 800; color: #1e3a8a;">Katalog Lengkap Kode Jenis Surat (${totalTypeCodesCount} Kode Resmi)</div>
                      <div style="font-size: 11.5px; color: #3b82f6; margin-top: 2px;">Digunakan otomatis oleh AI Copilot, AI Asisten, Word Pro, Mail Merge, dan Gudang Surat (termasuk PIP, Mutasi, PPDB, SKL, BOS, &amp; Keuangan).</div>
                    </div>
                  </div>

                  <div style="margin-bottom: 10px;">
                    <input type="search" id="input-letter-code-search" class="icon-input-control" value="${escapeHtml(letterCodeSearchQuery)}" placeholder="Cari kode atau jenis surat, mis: PIP, Mutasi, PPDB, SKL, BOS, SPPD, MoU..." style="width:100%; background:#ffffff; border:1px solid #93c5fd; border-radius:7px; padding:8px 11px; font-size:12.5px;">
                  </div>

                  <div id="letter-code-group-pills" style="display:flex; flex-wrap:wrap; gap:6px; margin-bottom:12px;">
                    <button type="button" class="pill-tab btn-letter-group ${letterCodeActiveGroup === 'ALL' ? 'active' : ''}" data-letter-group="ALL" style="font-size:11px; padding:4px 10px;">
                      Semua (${totalTypeCodesCount})
                    </button>
                    ${LETTER_TYPE_GROUPS.map(g => {
                      const count = Object.values(LETTER_TYPE_CODES).filter(it => it.group === g).length;
                      return `
                        <button type="button" class="pill-tab btn-letter-group ${letterCodeActiveGroup === g ? 'active' : ''}" data-letter-group="${escapeHtml(g)}" style="font-size:11px; padding:4px 10px;">
                          ${escapeHtml(g)} (${count})
                        </button>
                      `;
                    }).join('')}
                  </div>

                  <div id="letter-code-catalog-body" style="max-height: 460px; overflow-y: auto; padding-right: 4px;">
                    ${renderLetterCodeCatalogBodyHtml({
                      schoolCode: activeSchoolCode,
                      counter: nextCounter,
                      searchQuery: letterCodeSearchQuery,
                      activeGroup: letterCodeActiveGroup,
                      numberingPattern: activeNumberingPattern,
                      numberingPatternCustomized: Boolean(school.numberingPatternCustomized)
                    })}
                  </div>
                </div>
              </div>

            </div>

            <!-- KOLOM KANAN: PENGATURAN KOP SURAT -->
            <div class="ui-card" style="padding: 18px 20px; position: sticky; top: 18px;">
              <div style="display: flex; align-items: flex-start; gap: 10px; margin-bottom: 12px;">
                <span class="view-section-icon">${SVG_LAYERS(18)}</span>
                <div>
                  <h3 style="font-size: 16px; font-weight: 700; color: #0f172a; margin: 0;">Pengaturan Kop Surat</h3>
                  <p style="font-size: 12px; color: #64748b; margin: 2px 0 0 0;">
                    Atur tampilan, pilih template, dan kelola data kop surat sekolah.
                  </p>
                </div>
              </div>

              <!-- PRATINJAU KOP AKTIF -->
              <div style="border: 1px solid #cbd5e1; border-radius: 9px; background: #ffffff; padding: 8px; margin-bottom: 14px; box-shadow: inset 0 1px 2px rgba(0,0,0,0.03);">
                <img id="preview-active-kop-img" src="${activeKopUrl}" alt="Pratinjau Kop Surat Aktif" style="width: 100%; max-height: 105px; object-fit: contain; display: block;">
              </div>

              <!-- PILIH TEMPLATE KOP SURAT -->
              <div style="margin-bottom: 14px;">
                <div style="display: flex; align-items: center; gap: 6px; font-size: 12.5px; font-weight: 700; color: #0f172a;">
                  ${SVG_DOC_15}
                  <span>Pilih Template Kop Surat</span>
                </div>
                <div class="kop-template-grid">
                  ${kopGallery.map(k => {
                    const safeUrl = sanitizeSvgKopDataUrl(k.dataUrl || '');
                    const isActive = sanitizeSvgKopDataUrl(school.kopImage || '') === safeUrl || (!school.kopImage && k.isDefault);
                    return `
                      <button type="button" class="kop-template-tile btn-apply-school-kop ${isActive ? 'is-active' : ''}" data-id="${k.id}" title="${escapeHtml(k.name)}">
                        ${isActive ? `<span class="kop-check-badge">${uiIcon('check', 11)}</span>` : ''}
                        <img src="${safeUrl}" alt="${escapeHtml(k.name)}" style="width: 100%; height: 42px; object-fit: contain; display: block;">
                        <div style="font-size: 9.5px; font-weight: 600; color: #475569; margin-top: 4px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;">
                          ${escapeHtml(k.category || k.name)}
                        </div>
                      </button>
                    `;
                  }).join('')}
                </div>
              </div>

              <!-- OPSI TAMPILAN -->
              <div style="margin-bottom: 16px;">
                <div style="display: flex; align-items: center; gap: 6px; font-size: 12.5px; font-weight: 700; color: #0f172a; margin-bottom: 8px;">
                  ${SVG_GEAR_15}
                  <span>Opsi Tampilan</span>
                </div>
                <div style="display: flex; flex-direction: column; gap: 7px;">
                  <label class="toggle-switch-row">
                    <span style="display: flex; align-items: center; gap: 8px;">${SVG_IMAGE_15} <span>Tampilkan logo kiri (Pemerintah/Dinas)</span></span>
                    <span class="emerald-switch">
                      <input type="checkbox" name="showKopLeftLogo" ${school.showKopLeftLogo !== false ? 'checked' : ''}>
                      <span class="emerald-switch-slider"></span>
                    </span>
                  </label>
                  <label class="toggle-switch-row">
                    <span style="display: flex; align-items: center; gap: 8px;">${SVG_IMAGE_15} <span>Tampilkan logo kanan (Sekolah)</span></span>
                    <span class="emerald-switch">
                      <input type="checkbox" name="showKopRightLogo" ${school.showKopRightLogo !== false ? 'checked' : ''}>
                      <span class="emerald-switch-slider"></span>
                    </span>
                  </label>
                  <label class="toggle-switch-row">
                    <span style="display: flex; align-items: center; gap: 8px;">${SVG_IMAGE_15} <span>Tampilkan alamat, email, dan NPSN</span></span>
                    <span class="emerald-switch">
                      <input type="checkbox" name="showKopContact" ${school.showKopContact !== false ? 'checked' : ''}>
                      <span class="emerald-switch-slider"></span>
                    </span>
                  </label>
                </div>
              </div>

              <!-- AKSI FOOTER -->
              <div style="display: grid; grid-template-columns: 1fr 1.25fr; gap: 10px; padding-top: 4px;">
                <button type="button" id="btn-reset-school-default" class="btn btn-secondary" style="height: 40px; font-weight: 600; font-size: 12.5px; border-radius: 8px;">
                  ${uiIcon('reset', 14)}
                  <span>Reset ke Default</span>
                </button>
                <button type="submit" id="btn-save-school-profile" class="btn btn-primary" style="height: 40px; font-weight: 700; font-size: 12.5px; border-radius: 8px;">
                  ${uiIcon('save', 14)}
                  <span>Simpan Perubahan</span>
                </button>
              </div>
            </div>

          </div>
        </form>

      </div>
    </div>
  `;

  // Unit editor toggle inside Profil Sekolah (SMK <-> SMP)
  container.querySelectorAll('[data-edit-school-unit]').forEach(btn => {
    btn.addEventListener('click', () => {
      editingSchoolUnitId = btn.dataset.editSchoolUnit === 'smp' ? 'smp' : 'smk';
      renderSchoolProfileView(container);
    });
  });

  // Sub-tab switching without losing unsaved input values in DOM!
  const applySchoolSubTabInPlace = (nextTab) => {
    activeSchoolSubTab = nextTab || 'profil';
    container.querySelectorAll('.btn-school-subtab').forEach(b => {
      b.classList.toggle('active', (b.dataset.subtab || 'profil') === activeSchoolSubTab);
    });
    const staffPanel = container.querySelector('#staff-directory-panel');
    const schoolForm = container.querySelector('#form-school-profile');
    if (staffPanel) staffPanel.classList.toggle('hidden', activeSchoolSubTab !== 'guru');
    if (schoolForm) schoolForm.classList.toggle('hidden', activeSchoolSubTab === 'guru');
    container.querySelectorAll('.school-subtab-card').forEach(card => {
      const allowed = String(card.dataset.subtabs || '').split(/\s+/).filter(Boolean);
      card.classList.toggle('hidden', !allowed.includes(activeSchoolSubTab));
    });
  };
  container.querySelectorAll('.btn-school-subtab').forEach(btn => {
    btn.addEventListener('click', () => {
      applySchoolSubTabInPlace(btn.dataset.subtab || 'profil');
    });
  });

  // Panel Data Guru & PTK handlers
  const searchInput = container.querySelector('#input-search-staff');
  if (searchInput) {
    searchInput.addEventListener('input', () => {
      const selStart = searchInput.selectionStart;
      staffSearchQuery = searchInput.value;
      renderSchoolProfileView(container);
      const nextSearch = container.querySelector('#input-search-staff');
      if (nextSearch) {
        nextSearch.focus();
        try { nextSearch.setSelectionRange(selStart, selStart); } catch {}
      }
    });
  }

  container.querySelector('#btn-add-staff-member')?.addEventListener('click', () => {
    const nameEl = container.querySelector('#input-new-staff-name');
    const nipEl = container.querySelector('#input-new-staff-nip');
    const roleEl = container.querySelector('#input-new-staff-role');
    const unitEl = container.querySelector('#select-new-staff-unit');
    const nameVal = String(nameEl?.value || '').trim();
    if (!nameVal) {
      showToast('Masukkan nama lengkap guru terlebih dahulu.', 'warning');
      return;
    }
    store.addStaffMember({
      name: nameVal,
      nip: String(nipEl?.value || '').trim(),
      role: String(roleEl?.value || 'Guru').trim() || 'Guru',
      unitHint: unitEl?.value || 'yayasan'
    });
    showToast(`✓ Guru "${nameVal}" ditambahkan ke data sekolah & siap dikenali AI.`, 'success');
    renderSchoolProfileView(container);
  });

  container.querySelector('#btn-sync-staff-simdik')?.addEventListener('click', async (e) => {
    if (!getStoredAuthToken()) {
      showToast('Silakan login ke ruang kerja untuk menarik data live dari server SIMDIK.', 'warning');
      return;
    }
    const btn = e.currentTarget;
    btn.disabled = true;
    btn.innerHTML = `${uiIcon('loader', 13, 'spin-icon')} <span>Menarik SIMDIK...</span>`;
    try {
      const res = await syncSimdikDirectoryCloud();
      if (res.simdikStatus) store.setAuthSessionData({ simdikStatus: res.simdikStatus });
      if (res.ok && Array.isArray(res.staffDirectory)) {
        store.setStaffDirectory(res.staffDirectory, { customized: true });
        showToast(`✓ ${res.staffDirectory.length} Guru/Staf & NIP disinkronkan dari SIMDIK Core!`, 'success');
        renderSchoolProfileView(container);
      } else {
        showToast(res.error || 'Gagal menyinkronkan guru dari SIMDIK.', 'error');
      }
    } finally {
      if (document.body.contains(btn)) {
        btn.disabled = false;
        btn.innerHTML = `${uiIcon('refresh', 13)} <span>Sinkronkan Live dari SIMDIK</span>`;
      }
    }
  });

  container.querySelector('#btn-reset-staff-default')?.addEventListener('click', () => {
    if (confirm('Kembalikan daftar guru ke 27 data awal resmi Al-Hawari?')) {
      store.resetStaffDirectory();
      editingStaffId = '';
      staffSearchQuery = '';
      showToast('✓ Daftar 27 guru bawaan berhasil dipulihkan.', 'info');
      renderSchoolProfileView(container);
    }
  });

  container.querySelectorAll('.btn-edit-staff').forEach(btn => {
    btn.addEventListener('click', () => {
      editingStaffId = btn.dataset.id || '';
      renderSchoolProfileView(container);
    });
  });
  container.querySelectorAll('.btn-cancel-staff-edit').forEach(btn => {
    btn.addEventListener('click', () => {
      editingStaffId = '';
      renderSchoolProfileView(container);
    });
  });
  container.querySelectorAll('.btn-save-staff-edit').forEach(btn => {
    btn.addEventListener('click', () => {
      const id = btn.dataset.id;
      const row = container.querySelector(`[data-staff-row="${CSS.escape(id)}"]`);
      const nextName = String(row?.querySelector('.staff-edit-name-input')?.value || '').trim();
      const nextNip = String(row?.querySelector('.staff-edit-nip-input')?.value || '').trim();
      const nextRole = String(row?.querySelector('.staff-edit-role-input')?.value || 'Guru').trim();
      if (!nextName) {
        showToast('Nama guru tidak boleh kosong.', 'warning');
        return;
      }
      store.updateStaffMember(id, { name: nextName, nip: nextNip, role: nextRole });
      editingStaffId = '';
      showToast(`✓ Data guru "${nextName}" diperbarui.`, 'success');
      renderSchoolProfileView(container);
    });
  });
  container.querySelectorAll('.btn-del-staff').forEach(btn => {
    btn.addEventListener('click', () => {
      const id = btn.dataset.id;
      const target = staffList.find(t => t.id === id);
      if (!target) return;
      if (confirm(`Hapus "${target.name}" dari daftar guru sekolah?`)) {
        store.removeStaffMember(id);
        showToast(`Data "${target.name}" dihapus dari direktori.`, 'info');
        renderSchoolProfileView(container);
      }
    });
  });

  // Aksi cepat buat Surat Tugas langsung atas nama guru terpilih
  container.querySelectorAll('.btn-quick-st-teacher').forEach(btn => {
    btn.addEventListener('click', () => {
      const teacher = staffList.find(t => t.id === btn.dataset.id);
      if (!teacher) return;
      const targetUnit = (teacher.unitHint === 'smp' || teacher.unitHint === 'smk') ? teacher.unitHint : activeUnitId;
      const targetSchool = resolveSchoolProfileForUnit(targetUnit, store.getSchoolProfile(), store.getKopGallery());
      const curOpts = store.getLetterOptions();
      const docModel = buildSuratTugasSppdDocModel({
        assignees: [{ nama: teacher.name, jabatan: teacher.role || 'Guru' }],
        maksudTugas: '[Isi maksud penugasan]',
        tujuanLokasi: '[Lokasi Tujuan]'
      }, targetSchool, {
        ...curOpts,
        includeSuratTugas: true,
        includeSppd: true,
        paperSize: curOpts.paperSize || 'f4'
      });
      const converted = docModelToSmartPages(docModel, targetSchool);
      store.setState({
        document: docModel,
        smartDocument: {
          pages: converted.pages,
          meta: converted.meta,
          targetUnitId: targetUnit,
          schoolProfile: targetSchool
        }
      }, true);
      showToast(`✓ Draf Surat Tugas atas nama ${teacher.name} siap di Word Pro!`, 'success');
      const smartTab = document.querySelector('.nav-tab[data-tab="smart-canvas"]');
      if (smartTab) smartTab.click();
    });
  });

  // Aksi cepat buka AI Asisten dengan nama guru terpilih
  container.querySelectorAll('.btn-quick-ai-teacher').forEach(btn => {
    btn.addEventListener('click', () => {
      const teacher = staffList.find(t => t.id === btn.dataset.id);
      if (!teacher) return;
      const aiTab = document.querySelector('.nav-tab[data-tab="ai-chat"]');
      if (aiTab) aiTab.click();
      setTimeout(() => {
        const inputEl = document.querySelector('.aichat-page-shell [data-chat-input="1"]') || document.querySelector('[data-chat-input="1"]');
        if (inputEl) {
          inputEl.value = `Buatkan surat resmi atas nama guru ${teacher.name} (${teacher.role}) untuk keperluan `;
          inputEl.focus();
          inputEl.setSelectionRange(inputEl.value.length, inputEl.value.length);
        }
      }, 120);
      showToast(`Prompt surat untuk ${teacher.name} disiapkan di AI Asisten.`, 'info');
    });
  });

  // Bind pilih kop dari galeri
  container.querySelectorAll('.btn-apply-school-kop').forEach(btn => {
    btn.addEventListener('click', () => {
      const id = btn.dataset.id;
      const kop = store.getKopGallery().find(k => k.id === id);
      if (kop) {
        store.updateSchoolProfile({ kopImage: kop.dataUrl }, activeUnitId);
        showToast(`Kop aktif ${isSmp ? 'SMP' : 'SMK'} diatur ke: ${kop.name}`, 'success');
        renderSchoolProfileView(container);
      }
    });
  });

  // Reset ke default unit yang sedang diedit (SMP atau SMK)
  const btnReset = container.querySelector('#btn-reset-school-default');
  if (btnReset) {
    btnReset.addEventListener('click', () => {
      const unitLabel = isSmp ? 'SMP IT Al-Hawari - Cibiuk' : 'SMK IT Al-Hawari';
      if (confirm(`Kembalikan data profil sekolah dan kop surat ke pengaturan awal bawaan ${unitLabel}?`)) {
        const defaultCopy = getDefaultSchoolProfileForUnit(activeUnitId);
        defaultCopy.kopImage = getDefaultKopGalleryForUnit(activeUnitId)[0]?.dataUrl || DEFAULT_KOP_DATA_URL;
        defaultCopy.principalSignatureImage = '';
        defaultCopy.signatureUpdatedAt = '';
        defaultCopy.adminFinanceSignatureImage = '';
        defaultCopy.adminFinanceSignatureUpdatedAt = '';
        defaultCopy.showKopLeftLogo = true;
        defaultCopy.showKopRightLogo = true;
        defaultCopy.showKopContact = true;
        defaultCopy.numberingPatternCustomized = false;
        store.updateSchoolProfile(defaultCopy, activeUnitId);
        renderSchoolProfileView(container);
        showToast(`Profil ${unitLabel} dikembalikan ke pengaturan default.`, 'info');
      }
    });
  }

  // Helper membaca input teks yang sedang diketik agar upload TTD tidak menghapus ketikan belum tersimpan
  const collectFormFieldsDraft = (formEl) => {
    if (!formEl) return {};
    const fd = new FormData(formEl);
    const patch = {};
    for (const [key, val] of fd.entries()) {
      if (key === 'showKopLeftLogo' || key === 'showKopRightLogo' || key === 'showKopContact') continue;
      patch[key] = typeof val === 'string' ? val.trim() : val;
    }
    patch.showKopLeftLogo = !!formEl.querySelector('input[name="showKopLeftLogo"]')?.checked;
    patch.showKopRightLogo = !!formEl.querySelector('input[name="showKopRightLogo"]')?.checked;
    patch.showKopContact = !!formEl.querySelector('input[name="showKopContact"]')?.checked;
    return patch;
  };

  // Upload & Simpan Permanen Gambar TTD Digital (Kepsek & Administrasi Keuangan SMK/SMP)
  const form = container.querySelector('#form-school-profile');
  const bindSignatureUploader = (kind, unitKey) => {
    const unitLabel = unitKey === 'smp' ? 'SMP IT Al-Hawari - Cibiuk' : 'SMK IT Al-Hawari';
    const isAdminKind = kind === 'adminFinance';
    const idPrefix = isAdminKind ? 'admin-sig' : 'principal-sig';
    const imgField = isAdminKind ? 'adminFinanceSignatureImage' : 'principalSignatureImage';
    const timeField = isAdminKind ? 'adminFinanceSignatureUpdatedAt' : 'signatureUpdatedAt';
    const roleLabel = isAdminKind ? 'Administrasi Keuangan' : 'Kepala Sekolah';

    const sigInputEl = container.querySelector(`#input-${idPrefix}-file-${unitKey}`);
    const btnUploadSig = container.querySelector(`#btn-upload-${idPrefix}-${unitKey}`);
    const btnRemoveSig = container.querySelector(`#btn-remove-${idPrefix}-${unitKey}`);
    const chkCleanBg = container.querySelector(`#chk-${idPrefix}-clean-${unitKey}`);

    if (btnUploadSig && sigInputEl) {
      btnUploadSig.addEventListener('click', () => sigInputEl.click());
      sigInputEl.addEventListener('change', async (ev) => {
        const file = ev.target.files?.[0];
        ev.target.value = '';
        if (!file) return;
        const origHtml = btnUploadSig.innerHTML;
        btnUploadSig.disabled = true;
        btnUploadSig.innerHTML = `${uiIcon('loader', 13, 'spin-icon')}<span>Memproses TTD...</span>`;
        try {
          const processed = await processSignatureImageFile(file, {
            removeWhiteBg: chkCleanBg ? Boolean(chkCleanBg.checked) : true
          });
          const draftPatch = unitKey === activeUnitId ? collectFormFieldsDraft(form) : {};
          store.updateSchoolProfile({
            ...draftPatch,
            [imgField]: processed.dataUrl,
            [timeField]: new Date().toISOString()
          }, unitKey);
          showToast(`✓ TTD Digital ${roleLabel} ${unitLabel} (${processed.sizeLabel}) tersimpan permanen!`, 'success');
          renderSchoolProfileView(container);
        } catch (err) {
          btnUploadSig.disabled = false;
          btnUploadSig.innerHTML = origHtml;
          showToast(err?.message || `Gagal mengunggah gambar TTD ${roleLabel} ${unitLabel}.`, 'error');
        }
      });
    }

    if (btnRemoveSig) {
      btnRemoveSig.addEventListener('click', () => {
        if (!confirm(`Hapus gambar tanda tangan digital ${roleLabel} ${unitLabel}?`)) return;
        const draftPatch = unitKey === activeUnitId ? collectFormFieldsDraft(form) : {};
        store.updateSchoolProfile({
          ...draftPatch,
          [imgField]: '',
          [timeField]: ''
        }, unitKey);
        showToast(`Tanda tangan digital ${roleLabel} ${unitLabel} dihapus.`, 'info');
        renderSchoolProfileView(container);
      });
    }
  };

  bindSignatureUploader('principal', 'smk');
  bindSignatureUploader('principal', 'smp');
  bindSignatureUploader('adminFinance', 'smk');
  bindSignatureUploader('adminFinance', 'smp');

  // Live Preview & Katalog Kode Jenis Surat (Kartu 5)
  let numberingPatternDirty = false;
  const numberingInputEl = form?.querySelector('input[name="numberingPattern"]');
  const livePreviewContainer = container.querySelector('#numbering-pattern-live-preview');
  const letterCodeSearchEl = container.querySelector('#input-letter-code-search');
  const letterCatalogBodyEl = container.querySelector('#letter-code-catalog-body');

  const getCurrentCatalogPatternState = () => ({
    numberingPattern: String(numberingInputEl?.value ?? activeNumberingPattern ?? '').trim(),
    numberingPatternCustomized: Boolean(school.numberingPatternCustomized || numberingPatternDirty)
  });

  const refreshLetterCodeCatalog = () => {
    if (!letterCatalogBodyEl) return;
    const { numberingPattern: curPat, numberingPatternCustomized: curCust } = getCurrentCatalogPatternState();
    letterCatalogBodyEl.innerHTML = renderLetterCodeCatalogBodyHtml({
      schoolCode: activeSchoolCode,
      counter: nextCounter,
      searchQuery: letterCodeSearchQuery,
      activeGroup: letterCodeActiveGroup,
      numberingPattern: curPat,
      numberingPatternCustomized: curCust
    });
  };

  const refreshNumberingPreview = (rawPattern) => {
    if (livePreviewContainer) {
      livePreviewContainer.innerHTML = renderNumberingLivePreviewHtml({
        pattern: rawPattern,
        schoolCode: activeSchoolCode,
        counter: nextCounter
      });
    }
    refreshLetterCodeCatalog();
  };

  if (numberingInputEl) {
    numberingInputEl.addEventListener('input', () => {
      numberingPatternDirty = true;
      refreshNumberingPreview(numberingInputEl.value);
    });
  }
  container.querySelectorAll('[data-apply-numbering-preset]').forEach(btn => {
    btn.addEventListener('click', () => {
      const nextPattern = btn.dataset.applyNumberingPreset || '';
      if (!nextPattern) return;
      numberingPatternDirty = true;
      if (numberingInputEl) {
        numberingInputEl.value = nextPattern;
        numberingInputEl.dispatchEvent(new Event('input', { bubbles: true }));
      } else {
        refreshNumberingPreview(nextPattern);
      }
      container.querySelectorAll('[data-apply-numbering-preset]').forEach(b => {
        const isSelected = (b.dataset.applyNumberingPreset || '') === nextPattern;
        b.classList.toggle('btn-primary', isSelected);
        b.classList.toggle('btn-secondary', !isSelected);
      });
      showToast('Pola penomoran diterapkan ke form. Klik "Simpan Perubahan" untuk menyimpan permanen.', 'info');
    });
  });

  if (letterCodeSearchEl) {
    letterCodeSearchEl.addEventListener('input', () => {
      letterCodeSearchQuery = letterCodeSearchEl.value || '';
      refreshLetterCodeCatalog();
    });
  }
  container.querySelectorAll('[data-letter-group]').forEach(btn => {
    btn.addEventListener('click', () => {
      letterCodeActiveGroup = btn.dataset.letterGroup || 'ALL';
      container.querySelectorAll('[data-letter-group]').forEach(b => {
        b.classList.toggle('active', (b.dataset.letterGroup || 'ALL') === letterCodeActiveGroup);
      });
      refreshLetterCodeCatalog();
    });
  });
  if (letterCatalogBodyEl) {
    letterCatalogBodyEl.addEventListener('click', async (ev) => {
      const copyBtn = ev.target?.closest?.('[data-copy-sample-nomor]');
      if (!copyBtn) return;
      const sample = copyBtn.dataset.copySampleNomor || '';
      if (!sample) return;
      try {
        await navigator.clipboard.writeText(sample);
        showToast(`✓ Contoh nomor "${sample}" disalin.`, 'success');
      } catch {
        showToast(`Contoh nomor: ${sample}`, 'info');
      }
    });
  }

  // Form submit handling
  form.onsubmit = (e) => {
    e.preventDefault();
    const updated = collectFormFieldsDraft(form);
    updated.numberingPatternCustomized = Boolean(
      school.numberingPatternCustomized
      || numberingPatternDirty
      || (updated.numberingPattern && updated.numberingPattern !== unitDefault.numberingPattern)
    );
    store.updateSchoolProfile(updated, activeUnitId);
    renderSchoolProfileView(container);
    showToast(`Profil ${isSmp ? 'SMP IT Al-Hawari - Cibiuk' : 'SMK IT Al-Hawari'} dan kop surat berhasil disimpan permanen.`, 'success');
  };
}

function escapeHtml(str) {
  const div = document.createElement('div');
  div.textContent = str || '';
  return div.innerHTML;
}
