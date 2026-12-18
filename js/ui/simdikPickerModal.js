/**
 * js/ui/simdikPickerModal.js
 * Modal Pencarian Cepat Data Live Siswa & Guru/Staf dari API Core SIMDIK Al-Hawari.
 * Memungkinkan pengisian otomatis Surat Keterangan Siswa Aktif, Surat Tugas & SPPD Multi-Guru,
 * maupun penyisipan tabel biodata langsung ke Lembar Kerja & Word Pro.
 */

import { store } from '../state.js';
import {
  fetchSimdikRombelsCloud,
  fetchSimdikStudentsCloud,
  fetchSimdikTeachersCloud,
  getStoredAuthToken
} from '../sync/workspaceClient.js';
import { resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import { suratKeteranganTemplate } from '../letters/templates/suratKeterangan.js';
import { buildSuratTugasSppdDocModel } from '../letters/templates/suratTugasSppd.js';
import { showToast } from './notification.js';
import { uiIcon } from './icons.js';
import { smartSearchAndRank } from '../utils/smartSearch.js';

function esc(val) {
  const d = document.createElement('div');
  d.textContent = String(val ?? '');
  return d.innerHTML;
}

export function buildStudentFormPatchFromSimdik(student = {}) {
  const unitId = student.unitId === 'smp' ? 'smp' : 'smk';
  const state = store.getState();
  const school = resolveSchoolProfileForUnit(unitId, state.schoolProfile || {}, state.kopGallery || []);
  const dateNow = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const nextNo = store.getNextFormattedOutgoingNomor?.({
    title: 'SURAT KETERANGAN SISWA AKTIF',
    perihal: 'Keterangan Siswa Aktif',
    schoolProfile: school
  });
  const nisNisn = [student.nis, student.nisn].filter(Boolean).join(' / ') || '-';

  return {
    unitId,
    school,
    formPatch: {
      nomorSurat: nextNo?.nomorSurat || `421.3/001/KET.${unitId === 'smp' ? 'SMPITA' : 'SMKITA'}/XI/${new Date().getFullYear()}`,
      tanggalSurat: dateNow,
      perihal: 'Keterangan Siswa Aktif',
      namaSiswa: student.name || '',
      nisNisn,
      kelasJurusan: student.kelasJurusan || student.className || '-',
      ttl: student.ttl || '-',
      jenisKelamin: student.gender || 'Laki-laki',
      namaOrtu: student.parentName || '-',
      alamatSiswa: student.address || school.city || 'Garut',
      tahunAjaran: student.academicYear || `${new Date().getFullYear()}/${new Date().getFullYear() + 1}`
    }
  };
}

export function buildSuratKeteranganDocFromSimdikStudent(student = {}) {
  const { unitId, school, formPatch } = buildStudentFormPatchFromSimdik(student);
  const state = store.getState();
  const mergedForm = {
    ...(state.currentLetterForm || {}),
    ...formPatch
  };
  const docModel = suratKeteranganTemplate.generateDocumentModel(mergedForm, school, state.letterOptions || {});
  docModel.targetUnitId = unitId;
  return { docModel, unitId, school, formPatch: mergedForm };
}

export function buildSuratTugasSppdFromSimdikTeachers(teachers = [], preferredUnitId = '') {
  const list = Array.isArray(teachers) ? teachers.filter(Boolean) : [];
  const inferredUnit = preferredUnitId
    || (list.length > 0 && list.every(t => t.unitHint === 'smp') ? 'smp' : (store.getActiveUnitId?.() || 'smk'));
  const state = store.getState();
  const school = resolveSchoolProfileForUnit(inferredUnit, state.schoolProfile || {}, state.kopGallery || []);
  const nextNo = store.getNextFormattedOutgoingNomor?.({
    title: 'SURAT TUGAS',
    perihal: 'Surat Tugas Dinas',
    schoolProfile: school
  });
  const dateNow = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const docModel = buildSuratTugasSppdDocModel({
    nomorSurat: nextNo?.nomorSurat || '',
    tanggalSurat: dateNow,
    assignees: list.map(t => ({
      nama: t.name,
      jabatan: t.jabatan || t.role || 'Guru',
      nip: t.nip || '-'
    })),
    schoolProfile: school
  }, state.letterOptions || {});
  docModel.targetUnitId = inferredUnit;
  return { docModel, unitId: inferredUnit, school };
}

export function openSimdikPickerModal({
  initialTab = 'students',
  onApplyStudentLetter = null,
  onInsertStudentBlock = null,
  onApplyTeacherSppd = null,
  onInsertTeacherBlock = null
} = {}) {
  if (!getStoredAuthToken()) {
    showToast('Silakan login ke ruang kerja untuk mengambil data live dari SIMDIK.', 'warning');
    return;
  }

  document.getElementById('simdik-picker-modal')?.remove();

  const stateModal = {
    tab: initialTab === 'teachers' ? 'teachers' : 'students',
    qStudent: '',
    filterStudent: 'ALL',
    students: [],
    rombels: [],
    loadingStudents: false,
    qTeacher: '',
    teachers: [],
    selectedTeacherIds: new Set(),
    loadingTeachers: false,
    error: ''
  };

  const overlay = document.createElement('div');
  overlay.id = 'simdik-picker-modal';
  overlay.className = 'modal-overlay';
  document.body.appendChild(overlay);

  const closeModal = () => overlay.remove();

  const renderModal = () => {
    const activeRombels = stateModal.rombels.filter(r => r.isActiveSemester);
    const visibleTeachers = stateModal.teachers.filter(t => !t.isTechnicalAccount);
    const qTeacherTrim = stateModal.qTeacher.trim();
    const filteredTeachers = qTeacherTrim
      ? smartSearchAndRank(visibleTeachers, qTeacherTrim, t => [
          { value: t.name || '', weight: 4.5, isPrimary: true },
          { value: t.jabatan || '', weight: 2.6 },
          { value: t.homeroomClass || '', weight: 2.2 },
          { value: t.nip || '', weight: 2.5 }
        ]).map(x => x.item)
      : visibleTeachers;

    overlay.innerHTML = `
      <div class="modal-card" style="max-width:780px;width:95%;max-height:88vh;display:flex;flex-direction:column;padding:18px 20px;">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;padding-bottom:10px;border-bottom:1px solid #e2e8f0;">
          <div>
            <h3 style="margin:0;font-size:16px;color:#0f172a;display:flex;align-items:center;gap:8px;">
              <span style="color:#15803d;display:inline-flex;">${uiIcon('school', 18)}</span>
              <span>Database Live SIMDIK Sekolah (SMP &amp; SMK IT Al-Hawari)</span>
            </h3>
            <p style="margin:2px 0 0;font-size:12px;color:#64748b;">Pilih siswa atau guru untuk langsung membuat surat resmi atau menyisipkan biodata akurat tanpa ketik manual.</p>
          </div>
          <button type="button" id="simdik-modal-close" class="btn btn-sm btn-secondary btn-square-sm">${uiIcon('x', 15)}</button>
        </div>

        <div style="display:flex;gap:8px;margin:12px 0 10px;">
          <button type="button" class="pill-tab ${stateModal.tab === 'students' ? 'active' : ''}" data-simdik-tab="students">
            ${uiIcon('users', 14)} <span>Data Siswa</span>
          </button>
          <button type="button" class="pill-tab ${stateModal.tab === 'teachers' ? 'active' : ''}" data-simdik-tab="teachers">
            ${uiIcon('award', 14)} <span>Data Guru &amp; Staf (${filteredTeachers.length || 29})</span>
          </button>
        </div>

        ${stateModal.error ? `<div style="background:#fef2f2;border:1px solid #fecaca;color:#b91c1c;padding:8px 12px;border-radius:8px;font-size:12px;margin-bottom:10px;">${esc(stateModal.error)}</div>` : ''}

        ${stateModal.tab === 'students' ? `
          <form id="simdik-student-search-form" style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
            <input type="search" id="simdik-input-q-student" class="form-control" value="${esc(stateModal.qStudent)}" placeholder="Ketik Nama Siswa atau NIS (mis. Ahmad, Manzalia, 2526...)..." style="flex:1;min-width:200px;height:36px;" />
            <select id="simdik-select-rombel" class="form-control" style="max-width:220px;height:36px;font-size:12px;">
              <option value="ALL" ${stateModal.filterStudent === 'ALL' ? 'selected' : ''}>Semua Siswa Aktif</option>
              <option value="LEVEL:SMK" ${stateModal.filterStudent === 'LEVEL:SMK' ? 'selected' : ''}>Unit SMK Aktif</option>
              <option value="LEVEL:SMP" ${stateModal.filterStudent === 'LEVEL:SMP' ? 'selected' : ''}>Unit SMP Aktif</option>
              ${activeRombels.map(r => `<option value="ROMBEL:${esc(r.id)}" ${stateModal.filterStudent === `ROMBEL:${r.id}` ? 'selected' : ''}>[${esc(r.schoolLevel)}] ${esc(r.className)} (${r.studentCount})</option>`).join('')}
            </select>
            <button type="submit" class="btn btn-primary btn-sm" style="height:36px;padding:0 14px;" ${stateModal.loadingStudents ? 'disabled' : ''}>
              ${uiIcon(stateModal.loadingStudents ? 'loader' : 'search', 13, stateModal.loadingStudents ? 'spin-icon' : '')}
              <span>${stateModal.loadingStudents ? 'Mencari...' : 'Cari'}</span>
            </button>
          </form>

          <div style="flex:1;overflow-y:auto;border:1px solid #e2e8f0;border-radius:10px;min-height:240px;">
            <table class="enterprise-table">
              <thead>
                <tr>
                  <th>Nama Siswa &amp; NIS</th>
                  <th>Kelas / Unit</th>
                  <th>TTL &amp; Orang Tua</th>
                  <th style="text-align:right;">Tindakan Cepat</th>
                </tr>
              </thead>
              <tbody>
                ${stateModal.loadingStudents ? `
                  <tr><td colspan="4" style="text-align:center;padding:28px;color:#64748b;">Mengambil data live siswa dari SIMDIK...</td></tr>
                ` : stateModal.students.length === 0 ? `
                  <tr><td colspan="4" style="text-align:center;padding:28px;color:#64748b;">Tidak ada siswa ditemukan. Coba kata kunci lain.</td></tr>
                ` : stateModal.students.slice(0, 80).map((s, idx) => `
                  <tr>
                    <td>
                      <strong style="color:#0f172a;font-size:13px;">${esc(s.name)}</strong>
                      <div style="font-size:11px;color:#64748b;font-family:Consolas,monospace;">NIS: ${esc(s.nis || '-')}${s.nisn ? ` • NISN: ${esc(s.nisn)}` : ''}</div>
                    </td>
                    <td>
                      <span class="status-chip ${s.schoolLevel === 'SMP' ? 'status-chip-blue' : 'status-chip-green'}" style="font-size:10.5px;">${esc(s.schoolLevel)}</span>
                      <div style="font-size:12px;font-weight:600;color:#334155;margin-top:2px;">${esc(s.className || '-')}</div>
                    </td>
                    <td style="font-size:11.5px;color:#475569;">
                      <div>${esc(s.ttl || '-')}</div>
                      ${s.parentName ? `<div style="color:#64748b;">Ortu: ${esc(s.parentName)}</div>` : ''}
                    </td>
                    <td style="text-align:right;white-space:nowrap;">
                      <div style="display:inline-flex;gap:5px;">
                        ${onApplyStudentLetter ? `<button type="button" class="btn btn-sm btn-primary btn-simdik-make-sket" data-idx="${idx}" title="Buat Surat Keterangan Siswa Aktif otomatis">✨ Surat Ket. Aktif</button>` : ''}
                        ${onInsertStudentBlock ? `<button type="button" class="btn btn-sm btn-secondary btn-simdik-insert-stu" data-idx="${idx}">+ Sisipkan Data</button>` : ''}
                      </div>
                    </td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        ` : `
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:10px;">
            <input type="search" id="simdik-input-q-teacher" class="form-control" value="${esc(stateModal.qTeacher)}" placeholder="Cari nama guru, NIP, atau wali kelas..." style="flex:1;min-width:200px;height:36px;" />
            ${onApplyTeacherSppd ? `
              <button type="button" id="btn-simdik-make-sppd-selected" class="btn btn-primary btn-sm" style="height:36px;" ${stateModal.selectedTeacherIds.size === 0 ? 'disabled' : ''}>
                ${uiIcon('docClean', 13)} <span>Buat Surat Tugas &amp; SPPD (${stateModal.selectedTeacherIds.size} Terpilih)</span>
              </button>
            ` : ''}
          </div>

          <div style="flex:1;overflow-y:auto;border:1px solid #e2e8f0;border-radius:10px;min-height:240px;">
            <table class="enterprise-table">
              <thead>
                <tr>
                  <th style="width:36px;text-align:center;">✓</th>
                  <th>Nama Lengkap &amp; NIP</th>
                  <th>Jabatan / Wali Kelas</th>
                  <th>Unit</th>
                  <th style="text-align:right;">Tindakan</th>
                </tr>
              </thead>
              <tbody>
                ${stateModal.loadingTeachers ? `
                  <tr><td colspan="5" style="text-align:center;padding:28px;color:#64748b;">Memuat daftar guru &amp; staf dari SIMDIK...</td></tr>
                ` : filteredTeachers.map((t) => {
                  const checked = stateModal.selectedTeacherIds.has(t.id);
                  return `
                    <tr>
                      <td style="text-align:center;">
                        <input type="checkbox" class="chk-simdik-teacher" data-id="${esc(t.id)}" ${checked ? 'checked' : ''} />
                      </td>
                      <td>
                        <strong style="color:#0f172a;font-size:13px;">${esc(t.name)}</strong>
                        ${t.nip ? `<div style="font-size:11px;color:#64748b;font-family:Consolas,monospace;">NIP: ${esc(t.nip)}</div>` : ''}
                      </td>
                      <td style="font-size:12px;color:#334155;">${esc(t.jabatan || 'Guru')}</td>
                      <td>
                        <span class="status-chip ${t.unitHint === 'smp' ? 'status-chip-blue' : (t.unitHint === 'smk' ? 'status-chip-green' : '')}" style="font-size:10.5px;">
                          ${esc((t.unitHint || 'yayasan').toUpperCase())}
                        </span>
                      </td>
                      <td style="text-align:right;white-space:nowrap;">
                        <div style="display:inline-flex;gap:5px;">
                          ${onApplyTeacherSppd ? `<button type="button" class="btn btn-sm btn-primary btn-simdik-single-sppd" data-id="${esc(t.id)}">Surat Tugas</button>` : ''}
                          ${onInsertTeacherBlock ? `<button type="button" class="btn btn-sm btn-secondary btn-simdik-insert-tea" data-id="${esc(t.id)}">+ Sisipkan</button>` : ''}
                        </div>
                      </td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>
        `}
      </div>
    `;

    overlay.querySelector('#simdik-modal-close')?.addEventListener('click', closeModal);
    overlay.onclick = (ev) => { if (ev.target === overlay) closeModal(); };

    overlay.querySelectorAll('[data-simdik-tab]').forEach(btn => {
      btn.addEventListener('click', () => {
        stateModal.tab = btn.dataset.simdikTab;
        stateModal.error = '';
        renderModal();
        if (stateModal.tab === 'teachers' && stateModal.teachers.length === 0) {
          loadTeachers();
        }
      });
    });

    overlay.querySelector('#simdik-student-search-form')?.addEventListener('submit', (e) => {
      e.preventDefault();
      stateModal.qStudent = overlay.querySelector('#simdik-input-q-student')?.value || '';
      stateModal.filterStudent = overlay.querySelector('#simdik-select-rombel')?.value || 'ALL';
      loadStudents();
    });

    overlay.querySelector('#simdik-select-rombel')?.addEventListener('change', (e) => {
      stateModal.qStudent = overlay.querySelector('#simdik-input-q-student')?.value || '';
      stateModal.filterStudent = e.target.value || 'ALL';
      loadStudents();
    });

    overlay.querySelectorAll('.btn-simdik-make-sket').forEach(btn => {
      btn.addEventListener('click', () => {
        const stu = stateModal.students[Number(btn.dataset.idx)];
        if (!stu || !onApplyStudentLetter) return;
        onApplyStudentLetter(stu);
        closeModal();
      });
    });

    overlay.querySelectorAll('.btn-simdik-insert-stu').forEach(btn => {
      btn.addEventListener('click', () => {
        const stu = stateModal.students[Number(btn.dataset.idx)];
        if (!stu || !onInsertStudentBlock) return;
        onInsertStudentBlock(stu);
        closeModal();
      });
    });

    overlay.querySelector('#simdik-input-q-teacher')?.addEventListener('input', (e) => {
      const pos = e.target.selectionStart;
      stateModal.qTeacher = e.target.value;
      renderModal();
      const inp = overlay.querySelector('#simdik-input-q-teacher');
      if (inp) {
        inp.focus();
        try { inp.setSelectionRange(pos, pos); } catch {}
      }
    });

    overlay.querySelectorAll('.chk-simdik-teacher').forEach(chk => {
      chk.addEventListener('change', () => {
        const id = chk.dataset.id;
        if (chk.checked) stateModal.selectedTeacherIds.add(id);
        else stateModal.selectedTeacherIds.delete(id);
        renderModal();
      });
    });

    overlay.querySelector('#btn-simdik-make-sppd-selected')?.addEventListener('click', () => {
      const picked = stateModal.teachers.filter(t => stateModal.selectedTeacherIds.has(t.id));
      if (!picked.length || !onApplyTeacherSppd) return;
      onApplyTeacherSppd(picked);
      closeModal();
    });

    overlay.querySelectorAll('.btn-simdik-single-sppd').forEach(btn => {
      btn.addEventListener('click', () => {
        const t = stateModal.teachers.find(x => x.id === btn.dataset.id);
        if (!t || !onApplyTeacherSppd) return;
        onApplyTeacherSppd([t]);
        closeModal();
      });
    });

    overlay.querySelectorAll('.btn-simdik-insert-tea').forEach(btn => {
      btn.addEventListener('click', () => {
        const t = stateModal.teachers.find(x => x.id === btn.dataset.id);
        if (!t || !onInsertTeacherBlock) return;
        onInsertTeacherBlock(t);
        closeModal();
      });
    });
  };

  async function loadStudents() {
    stateModal.loadingStudents = true;
    stateModal.error = '';
    renderModal();
    const query = { activeOnly: 'true', limit: 80 };
    if (stateModal.qStudent.trim()) query.q = stateModal.qStudent.trim();
    if (stateModal.filterStudent.startsWith('ROMBEL:')) {
      query.rombelId = stateModal.filterStudent.slice('ROMBEL:'.length);
    } else if (stateModal.filterStudent === 'LEVEL:SMK') {
      query.schoolLevel = 'SMK';
      if (!query.q) query.allPages = 'true';
    } else if (stateModal.filterStudent === 'LEVEL:SMP') {
      query.schoolLevel = 'SMP';
      if (!query.q) query.allPages = 'true';
    }
    const res = await fetchSimdikStudentsCloud(query);
    stateModal.loadingStudents = false;
    if (res.ok && Array.isArray(res.students)) {
      stateModal.students = res.students;
    } else {
      stateModal.error = res.error || 'Gagal memuat daftar siswa SIMDIK.';
    }
    renderModal();
  }

  async function loadTeachers() {
    stateModal.loadingTeachers = true;
    stateModal.error = '';
    renderModal();
    const res = await fetchSimdikTeachersCloud({ limit: 200 });
    stateModal.loadingTeachers = false;
    if (res.ok && Array.isArray(res.teachers)) {
      stateModal.teachers = res.teachers;
    } else {
      stateModal.error = res.error || 'Gagal memuat daftar guru SIMDIK.';
    }
    renderModal();
  }

  renderModal();
  fetchSimdikRombelsCloud({ activeOnly: 'true' }).then((res) => {
    if (res?.ok && Array.isArray(res.rombels)) {
      stateModal.rombels = res.rombels;
      if (document.body.contains(overlay)) renderModal();
    }
  }).catch(() => {});

  if (stateModal.tab === 'teachers') loadTeachers();
  else loadStudents();
}
