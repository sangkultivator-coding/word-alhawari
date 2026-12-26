/**
 * Public QR Digital Verification Portal View (?v=<verificationId>)
 *
 * Displayed cleanly on mobile/desktop when someone scans the printed QR Code
 * on an authorized SMK IT Al-Hawari outgoing letter.
 * Fetches live verification status (SAH / REVOKED / NOT FOUND) from Netlify Functions + Blobs,
 * and presents structured details tailored to the exact letter typeCode plus
 * the chosen authorizing authority statement (Kepala Sekolah / Tata Usaha / Keduanya).
 */

import { store } from '../state.js';
import { DEFAULT_SCHOOL_PROFILE } from '../letters/schoolProfile.js';
import { fetchCloudVerification, getTypeLabel } from '../letters/verification.js';

function esc(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatDateTimeId(isoString) {
  if (!isoString) return '-';
  try {
    const d = new Date(isoString);
    if (Number.isNaN(d.getTime())) return String(isoString);
    return d.toLocaleString('id-ID', {
      day: 'numeric',
      month: 'long',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit'
    }) + ' WIB';
  } catch {
    return String(isoString);
  }
}

function getSignerRoleBadge(role) {
  if (role === 'tata_usaha') return 'Disahkan Atas Nama Tata Usaha (TU)';
  if (role === 'kepsek_dan_tu') return 'Disahkan Atas Nama Kepala Sekolah & Tata Usaha (TU)';
  return 'Disahkan Atas Nama Kepala Sekolah';
}

export function buildVerificationCardHtml(v, { isLocalPreview = false } = {}) {
  const isSah = v.status === 'sah';
  const isRevoked = v.status === 'revoked';
  const isCertificate = String(v.typeCode || '').toUpperCase() === 'SERT';
  const logoSrc = v.schoolLogo || store.getState().schoolProfile?.logo || DEFAULT_SCHOOL_PROFILE.logo || '';
  const rawTypeLabel = v.typeLabel && typeof v.typeLabel === 'object' ? v.typeLabel.label : v.typeLabel;
  const typeLabel = (rawTypeLabel && rawTypeLabel !== '[object Object]') ? rawTypeLabel : getTypeLabel(v.typeCode);
  const details = Array.isArray(v.details) && v.details.length > 0
    ? v.details
    : [
        { label: 'Jenis Dokumen', value: `${typeLabel} (${v.typeCode || 'TU'})` },
        { label: isCertificate ? 'Nomor Sertifikat Resmi' : 'Nomor Surat Resmi', value: v.nomorSurat || '-' },
        { label: isCertificate ? 'Judul Piagam / Sertifikat' : 'Judul Surat', value: v.title || '-' },
        { label: isCertificate ? 'Kegiatan / Predikat' : 'Perihal', value: v.perihal || '-' },
        { label: isCertificate ? 'Nama Penerima' : 'Tujuan / Penerima', value: v.recipientName || '-' },
        { label: isCertificate ? 'Tanggal Diterbitkan' : 'Tanggal Surat', value: v.tanggalSurat || '-' }
      ];

  const isTampered = v.integrityStatus === 'tampered';
  const isCryptoVerified = Boolean(v.cryptoVerified && v.integrityStatus === 'verified');
  const statusHtml = isTampered
    ? `
      <div class="verify-status-hero verify-status-revoked">
        <div class="verify-status-icon">!</div>
        <div>
          <div class="verify-status-kicker">PERINGATAN INTEGRITAS KRIPTOGRAFI</div>
          <h2>SEGEL DIGITAL TIDAK COCOK</h2>
          <p>Data catatan pengesahan ini tidak lulus pemeriksaan tanda tangan kriptografi server (HMAC-SHA256). Hubungi Tata Usaha sekolah untuk verifikasi manual.</p>
        </div>
      </div>
    `
    : isSah
    ? `
      <div class="verify-status-hero verify-status-sah">
        <div class="verify-status-icon">✓</div>
        <div>
          <div class="verify-status-kicker">${isCryptoVerified
            ? (isCertificate ? 'CAP LEGAL DIGITAL ASLI &amp; SEGEL HMAC-SHA256 VALID' : 'VERIFIKASI DIGITAL &amp; SEGEL HMAC-SHA256 VALID')
            : (isCertificate ? 'CAP LEGAL DIGITAL ASLI TERVERIFIKASI' : 'VERIFIKASI DIGITAL BERHASIL')}</div>
          <h2>${isCertificate ? 'SERTIFIKAT ASLI &amp; TERVERIFIKASI' : 'DOKUMEN ASLI &amp; DINYATAKAN SAH'}</h2>
          <p>${isCertificate
            ? `Sertifikat / Piagam ini terdaftar resmi dan tervalidasi keasliannya melalui Cap Legal Digital ${esc(v.schoolName || 'SMK IT Al-Hawari')}.`
            : `Surat keluar ini terdaftar resmi dalam sistem persuratan ${esc(v.schoolName || 'SMK IT Al-Hawari')}.`}</p>
        </div>
      </div>
    `
    : isRevoked
    ? `
      <div class="verify-status-hero verify-status-revoked">
        <div class="verify-status-icon">⛔</div>
        <div>
          <div class="verify-status-kicker">PERINGATAN KEABSAHAN</div>
          <h2>PENGESAHAN TELAH DICABUT</h2>
          <p>Surat ini sebelumnya terdaftar, namun status pengesahannya telah dibatalkan pada ${esc(formatDateTimeId(v.revokedAt))}${v.revokedReason ? ` (${esc(v.revokedReason)})` : ''}.</p>
        </div>
      </div>
    `
    : `
      <div class="verify-status-hero verify-status-warn">
        <div class="verify-status-icon">⚠️</div>
        <div>
          <div class="verify-status-kicker">STATUS LOKAL</div>
          <h2>BELUM DISINKRONKAN KE CLOUD</h2>
          <p>Data surat ini baru tersimpan pada perangkat lokal dan belum tersinkron ke server verifikasi publik.</p>
        </div>
      </div>
    `;

  return `
    <div class="verify-card">
      <div class="verify-school-banner">
        ${logoSrc ? `<img src="${esc(logoSrc)}" alt="Logo Sekolah" class="verify-school-logo" />` : '<div class="verify-school-logo-fallback">🏫</div>'}
        <div class="verify-school-meta">
          <div class="verify-portal-tag">${isCertificate ? 'PORTAL VERIFIKASI SERTIFIKAT &amp; CAP LEGAL ASLI' : 'PORTAL VERIFIKASI SURAT RESMI'}</div>
          <h1>${esc(v.schoolName || 'SMK IT Al-Hawari')}</h1>
          <p>${v.schoolNpsn ? `NPSN: ${esc(v.schoolNpsn)} • ` : ''}${esc(v.schoolAddress || 'Cibiuk, Kabupaten Garut')}</p>
        </div>
      </div>

      ${isLocalPreview ? `
        <div class="verify-local-notice">
          ℹ️ Pratinjau dari Arsip Lokal Perangkat (pastikan tombol <strong>Sinkron Cloud</strong> sudah aktif sebelum dokumen diedarkan agar dapat dipindai dari HP mana saja).
        </div>
      ` : ''}

      ${statusHtml}

      <div class="verify-section">
        <div class="verify-section-header">
          <span>${isCertificate ? 'Validasi Cap Legal Digital Asli' : 'Pernyataan Pengesahan Pejabat'}</span>
          <span class="verify-role-pill">${esc(isCertificate ? 'Cap Legal Resmi · Validasi Keaslian' : getSignerRoleBadge(v.signerRole))}</span>
        </div>
        <div class="verify-authority-box">
          <p class="verify-statement-text">${esc(v.verificationStatement || `Dokumen ini diterbitkan resmi atas nama ${v.signerTitle || 'Kepala Sekolah'} (${v.signerName || '-'}).`)}</p>
          <div class="verify-signer-grid">
            <div>
              <span class="verify-field-label">${isCertificate ? 'Pejabat Penerbit' : 'Pejabat Pengesahan'}</span>
              <strong>${esc(v.signerName || '-')}</strong>
            </div>
            <div>
              <span class="verify-field-label">Jabatan Resmi</span>
              <strong>${esc(v.signerTitle || 'Kepala Sekolah')}</strong>
            </div>
            <div>
              <span class="verify-field-label">NIP / NUPTK</span>
              <strong>${esc(v.signerNip && v.signerNip !== '-' ? v.signerNip : '-')}</strong>
            </div>
            <div>
              <span class="verify-field-label">${isCertificate ? 'Waktu Registrasi Cap Legal' : 'Waktu Pengesahan'}</span>
              <strong>${esc(formatDateTimeId(v.issuedAt || v.authorizedAt))}</strong>
            </div>
          </div>
          ${!isCertificate && !isTampered && v.status !== 'revoked' && typeof v.signerSignatureImage === 'string' && v.signerSignatureImage.startsWith('data:image/') ? `
            <div class="verify-digital-sig-box">
              <div class="verify-digital-sig-badge">Tanda Tangan Digital Kepala Sekolah</div>
              <div class="verify-digital-sig-frame">
                <img src="${esc(v.signerSignatureImage)}" alt="Tanda Tangan Digital ${esc(v.principalName || v.signerName || 'Kepala Sekolah')}" class="verify-digital-sig-img" />
              </div>
              <div class="verify-digital-sig-meta">
                <div class="verify-digital-sig-name">${esc(v.signerRole === 'kepsek_dan_tu' ? (v.principalName || v.signerName || 'Kepala Sekolah') : (v.signerName || v.principalName || 'Kepala Sekolah'))}</div>
                <div class="verify-digital-sig-title">Kepala ${esc(v.schoolName || 'Sekolah')}${v.signerNip && v.signerNip !== '-' ? ` • NIP/NUPTK: ${esc(v.signerNip)}` : ''}</div>
              </div>
            </div>
          ` : ''}
        </div>
      </div>

      <div class="verify-section">
        <div class="verify-section-header">
          <span>Detil Informasi Dokumen</span>
          <span class="verify-type-pill">${esc(v.typeCode || 'TU')} • ${esc(typeLabel)}</span>
        </div>
        <div class="verify-details-list">
          ${details.map(row => `
            <div class="verify-detail-row">
              <div class="verify-detail-label">${esc(row.label)}</div>
              <div class="verify-detail-value">${esc(row.value)}</div>
            </div>
          `).join('')}
          <div class="verify-detail-row">
            <div class="verify-detail-label">Kode Registrasi QR</div>
            <div class="verify-detail-value verify-mono">${esc(v.verificationId)}</div>
          </div>
          ${v.docFingerprint ? `
            <div class="verify-detail-row">
              <div class="verify-detail-label">Sidik Jari Digital (SHA-256)</div>
              <div class="verify-detail-value verify-mono">${esc(v.docFingerprint)}${isCryptoVerified ? ' • Segel HMAC Valid' : ''}</div>
            </div>
          ` : ''}
        </div>
      </div>

      <div class="verify-footer">
        <span>Sistem Persuratan Digital ${esc(v.schoolName || 'SMK IT Al-Hawari')} • Terverifikasi melalui Barcode QR</span>
        <a href="${esc((typeof window !== 'undefined' && window?.location?.pathname) ? window.location.pathname : '/')}" class="verify-admin-link">Masuk ke Portal Admin TU →</a>
      </div>
    </div>
  `;
}

export async function renderQrVerificationView(container, verificationId, { localFallbackOnly = false, isInlinePreview = false, onClosePreview = null } = {}) {
  if (!isInlinePreview) {
    document.body.classList.add('verify-mode');
  }
  const cleanId = String(verificationId || '').trim();

  container.innerHTML = `
    <div class="${isInlinePreview ? 'verify-inline-root' : 'verify-scroll-root'}">
      <div class="verify-page-shell">
        <div class="verify-loading-card">
          <div class="verify-spinner"></div>
          <h3>Memeriksa Keaslian Dokumen...</h3>
          <p>Menghubungi catatan resmi Barcode QR <code>${esc(cleanId)}</code></p>
        </div>
      </div>
    </div>
  `;

  const shell = container.querySelector('.verify-page-shell');

  if (!cleanId) {
    shell.innerHTML = `
      <div class="verify-card">
        <div class="verify-status-hero verify-status-invalid">
          <div class="verify-status-icon">❌</div>
          <div>
            <div class="verify-status-kicker">KODE TIDAK VALID</div>
            <h2>KODE VERIFIKASI KOSONG</h2>
            <p>Parameter verifikasi <code>?v=</code> tidak ditemukan pada tautan QR yang dipindai.</p>
          </div>
        </div>
        <div class="verify-footer">
          <a href="${esc(window.location.pathname || '/')}" class="verify-admin-link">Buka Aplikasi Persuratan →</a>
        </div>
      </div>
    `;
    return;
  }

  let cloudResult = { ok: false };
  if (!localFallbackOnly) {
    cloudResult = await fetchCloudVerification(cleanId);
  }

  if (cloudResult.ok && cloudResult.verification) {
    shell.innerHTML = buildVerificationCardHtml(cloudResult.verification, { isLocalPreview: false });
    return;
  }

  // Fallback check on local device IndexedDB (wait briefly if DB still loading)
  let localEntry = store.getOutgoingLetterByVerificationId(cleanId);
  if (!localEntry) {
    await new Promise(r => setTimeout(r, 450));
    localEntry = store.getOutgoingLetterByVerificationId(cleanId);
  }

  if (localEntry) {
    const resolvedSchool = (typeof store.getEffectiveSchoolForDocument === 'function'
      ? store.getEffectiveSchoolForDocument(localEntry.documentSnapshot || localEntry)
      : null) || store.getState().schoolProfile || DEFAULT_SCHOOL_PROFILE;
    const school = {
      ...resolvedSchool,
      name: resolvedSchool.schoolName || resolvedSchool.name || 'SMK IT AL-HAWARI'
    };
    const localRole = localEntry.signerRole || 'kepala_sekolah';
    const localSigImg = localEntry.verificationStatus !== 'revoked' && localRole !== 'tata_usaha'
      && typeof school.principalSignatureImage === 'string' && school.principalSignatureImage.startsWith('data:image/')
      ? school.principalSignatureImage
      : '';
    const localRecord = {
      signerSignatureImage: localSigImg,
      principalName: school.principalName || '',
      verificationId: localEntry.verificationId,
      status: localEntry.cloudSynced ? (localEntry.verificationStatus || 'sah') : (localEntry.verificationStatus === 'revoked' ? 'revoked' : 'local_only'),
      typeCode: localEntry.typeCode,
      typeLabel: getTypeLabel(localEntry.typeCode),
      nomorSurat: localEntry.nomorSurat,
      title: localEntry.title,
      perihal: localEntry.perihal,
      recipientName: localEntry.recipientName,
      tanggalSurat: localEntry.tanggalSurat,
      schoolName: school.name,
      schoolNpsn: school.npsn,
      schoolAddress: [school.address, school.district, school.regency].filter(Boolean).join(', '),
      signerRole: localEntry.signerRole,
      signerTitle: localEntry.signerTitle,
      signerName: localEntry.signerName,
      signerNip: localEntry.signerNip,
      verificationStatement: localEntry.verificationStatement,
      details: localEntry.verificationDetails,
      issuedAt: localEntry.authorizedAt || localEntry.recordedAt,
      revokedAt: localEntry.revokedAt,
      revokedReason: localEntry.revokedReason
    };
    shell.innerHTML = buildVerificationCardHtml(localRecord, { isLocalPreview: !localEntry.cloudSynced || localFallbackOnly });
    return;
  }

  const isOfflineOrServerUnavailable = cloudResult.offline || cloudResult.status === 0 || cloudResult.status >= 500;
  shell.innerHTML = `
    <div class="verify-card">
      <div class="verify-school-banner">
        <div class="verify-school-meta">
          <div class="verify-portal-tag">PORTAL VERIFIKASI SURAT RESMI</div>
          <h1>${esc(DEFAULT_SCHOOL_PROFILE.schoolName)}</h1>
        </div>
      </div>
      <div class="verify-status-hero ${isOfflineOrServerUnavailable ? 'verify-status-warn' : 'verify-status-invalid'}">
        <div class="verify-status-icon">${isOfflineOrServerUnavailable ? '📡' : '❌'}</div>
        <div>
          <div class="verify-status-kicker">${isOfflineOrServerUnavailable ? 'GANGGUAN KONEKSI' : 'VERIFIKASI DITOLAK'}</div>
          <h2>${isOfflineOrServerUnavailable ? 'SERVER VERIFIKASI TIDAK TERJANGKAU' : 'DOKUMEN TIDAK TERDAFTAR / TIDAK SAH'}</h2>
          <p>${isOfflineOrServerUnavailable
            ? esc(cloudResult.error || 'Tidak dapat terhubung ke server verifikasi. Pastikan perangkat terhubung ke internet.')
            : `Kode Barcode QR <strong>${esc(cleanId)}</strong> tidak ditemukan dalam arsip Surat Keluar resmi sekolah.`}</p>
        </div>
      </div>
      <div class="verify-footer">
        <span>Kode dicek: <code class="verify-mono">${esc(cleanId)}</code></span>
        <a href="${esc(window.location.pathname || '/')}" class="verify-admin-link">Buka Sistem Persuratan →</a>
      </div>
    </div>
  `;
}
