/**
 * netlify/functions/workspace.mjs
 * API Terpusat Multi-Pengguna (Admin / Kepsek / TU) untuk Sinkronisasi Cloud,
 * Kontrol Delegasi Hak Pengesahan Legal, Gudang API AI Tanpa Batas, & Bridge Google Drive.
 */

import crypto from 'node:crypto';
import zlib from 'node:zlib';
import {
  BLOB_KEYS,
  authenticateRequest,
  bumpSyncMeta,
  callGasBridge,
  canUserRevokeLetter,
  canUserUseSignerRole,
  checkLoginRateLimit,
  claimNextOutgoingSequence,
  clearLoginFailures,
  computeVerificationSeal,
  defaultVerificationStoreFactory,
  defaultWorkspaceStoreFactory,
  deleteUnitBlob,
  ensureInitialUsers,
  getDriveConfigSafe,
  getEffectivePermissions,
  getPrivateWorkspace,
  getSyncMeta,
  getUnitBlob,
  getUnitDefaultsSnapshot,
  hashPasswordWithSalt,
  isProtectedBuiltInAccount,
  isSuperAdminUser,
  jsonResponse,
  mergeApiVaultData,
  mergeCollectionById,
  mergeCollectionByNewest,
  normalizeUserUnitScope,
  recordLoginFailure,
  resolveRequestUnit,
  resolveServerHmacSecret,
  sanitizePublicUser,
  savePrivateWorkspace,
  setUnitBlob,
  sha256Hex,
  signSessionToken,
  stripRedundantSchoolMediaFromDoc,
  stripRedundantSchoolMediaFromProfile,
  verifyPasswordHash
} from './_lib/workspaceStore.mjs';
import {
  authenticateViaSimdikSso,
  fetchSimdikRombels,
  fetchSimdikStudents,
  fetchSimdikTeachers,
  getSimdikConfigSafe,
  probeSimdikRaw,
  saveSimdikStatusUpdate,
  testAndSummarySimdikConnection
} from './_lib/simdikBridge.mjs';
import { mergeStaffDirectoryWithDefaults } from '../../js/letters/staffDirectory.js';
import {
  applySignatureModeToDocModel,
  buildSignerSelectionInfo,
  buildVerificationId,
  buildVerificationPayload,
  buildVerificationUrl,
  generateQrPngDataUrl
} from '../../js/letters/verification.js';
import { renderDocx } from '../../js/docx/render.js';
import {
  detectIncomingFileKind,
  formatIncomingCode,
  getNextIncomingSequence,
  sortIncomingLetters
} from '../../js/letters/incoming.js';
import {
  detectGeneralDocFileKind,
  detectGeneralDocTypeGroup,
  filterAndSortGeneralDocs,
  formatGeneralDocCode,
  getGeneralDocMimeFromName,
  getNextGeneralDocSequence,
  isAllowedGeneralDocFile,
  normalizeGeneralDocTags,
  sanitizeDriveCompatibleFolderName
} from '../../js/letters/generalDocs.js';
import { sanitizeSignatureDataUrl } from '../../js/letters/signatureMedia.js';
import {
  resolveSchoolProfileForUnit,
  detectTargetUnitFromText,
  normalizeSchoolProfileNaming
} from '../../js/letters/schoolProfile.js';
import { getDefaultKopGalleryForUnit } from '../../js/letters/defaultKop.js';

function resolveOutgoingLetterUnit({ entry = null, payload = null, schoolProfile = null, fallbackUnitId = 'smk' } = {}) {
  const explicit = String(
    entry?.unitId ||
    entry?.targetUnitId ||
    entry?.documentSnapshot?.targetUnitId ||
    payload?.unitId ||
    ''
  ).toLowerCase();
  if (explicit === 'smp' || explicit === 'smk') return explicit;
  const hay = [
    payload?.schoolName || '',
    payload?.nomorSurat || '',
    payload?.principalName || '',
    entry?.nomorSurat || '',
    entry?.title || '',
    entry?.signerName || '',
    schoolProfile?.unitId === 'smp' ? 'smp' : ''
  ].join(' ');
  const detected = detectTargetUnitFromText(hay, null);
  return detected || (fallbackUnitId === 'smp' ? 'smp' : 'smk');
}

async function resolveEffectiveUnitSchool(wsStore, workspaceUnitId, targetUnitId, storedWorkspaceSchool, bodySchoolProfile, defaults) {
  const cleanUnit = targetUnitId === 'smp' ? 'smp' : 'smk';
  const baseSource = storedWorkspaceSchool || bodySchoolProfile || defaults.schoolProfile;
  let resolved = resolveSchoolProfileForUnit(cleanUnit, baseSource);
  if (cleanUnit === 'smp' && !resolved.principalSignatureImage && workspaceUnitId !== 'smp' && wsStore) {
    try {
      const legacySmpSchool = await getUnitBlob(wsStore, 'smp', BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' });
      if (legacySmpSchool) {
        resolved = resolveSchoolProfileForUnit('smp', legacySmpSchool);
      }
    } catch {}
  }
  return resolved;
}

export const config = {
  path: ['/api/workspace', '/api/workspace/:action']
};

function sortOutgoingList(list = []) {
  return [...list].sort((a, b) => {
    const yDiff = Number(b.year || 0) - Number(a.year || 0);
    if (yDiff !== 0) return yDiff;
    return (Number(b.sequenceNumber) || 0) - (Number(a.sequenceNumber) || 0);
  });
}

function syncNomorSequence(nomorSurat = '', claimedSeq = 1) {
  const padded = String(Math.max(1, Number(claimedSeq) || 1)).padStart(3, '0');
  const raw = String(nomorSurat || '').trim();
  if (!raw) return padded;
  // Ganti segmen 2-5 digit di antara garis miring (mis. 421.3/001/KET...)
  if (/\/\s*\d{2,5}\s*\//.test(raw)) {
    return raw.replace(/\/\s*\d{2,5}\s*\//, `/${padded}/`);
  }
  return raw;
}

function buildPublicVerificationRecord(payload = {}, actorUser = null, delegated = false) {
  const nowIso = new Date().toISOString();
  const signerRole = String(payload.signerRole || 'kepala_sekolah').slice(0, 40);
  const schoolName = String(payload.schoolName || 'SMK IT AL-HAWARI').slice(0, 160);
  const unitId = payload.unitId === 'smp' || /\bsmp\b/i.test(schoolName) ? 'smp' : 'smk';
  const rawSig = signerRole === 'tata_usaha' ? '' : (payload.signerSignatureImage || '');
  return {
    verificationId: String(payload.verificationId || '').trim(),
    unitId,
    status: 'sah',
    sequenceNumber: Number(payload.sequenceNumber) || 0,
    year: String(payload.year || ''),
    typeCode: String(payload.typeCode || 'DINAS').toUpperCase().slice(0, 20),
    typeLabel: String(payload.typeLabel || 'Surat Dinas Sekolah').slice(0, 120),
    nomorSurat: String(payload.nomorSurat || '-').slice(0, 120),
    title: String(payload.title || 'SURAT DINAS').slice(0, 180),
    perihal: String(payload.perihal || payload.title || '-').slice(0, 220),
    recipientName: String(payload.recipientName || '-').slice(0, 180),
    tanggalSurat: String(payload.tanggalSurat || '-').slice(0, 80),
    schoolName,
    schoolNpsn: String(payload.schoolNpsn || '').slice(0, 40),
    schoolAddress: String(payload.schoolAddress || '').slice(0, 240),
    signerRole,
    signerTitle: String(payload.signerTitle || 'Kepala Sekolah').slice(0, 120),
    signerName: String(payload.signerName || 'Kepala Sekolah').slice(0, 140),
    principalName: String(payload.principalName || '').slice(0, 140),
    signerNip: String(payload.signerNip || '-').slice(0, 60),
    signerSignatureImage: sanitizeSignatureDataUrl(rawSig),
    verificationStatement: String(payload.verificationStatement || '').slice(0, 400),
    details: Array.isArray(payload.details)
      ? payload.details.slice(0, 14).map(d => ({
          label: String(d?.label || '').slice(0, 80),
          value: String(d?.value || '').slice(0, 200)
        }))
      : [],
    summary: String(payload.summary || '').slice(0, 320),
    issuedAt: nowIso,
    updatedAt: nowIso,
    revokedAt: null,
    revokedReason: '',
    authorizedByUser: actorUser?.username || '',
    authorizedByRole: actorUser?.role || '',
    delegatedByKepsek: Boolean(delegated),
    manageHash: sha256Hex(payload.manageToken || '')
  };
}

function stripVerificationSecrets(record) {
  if (!record || typeof record !== 'object') return null;
  const { manageHash, signatureMac, ...rest } = record;
  if (signatureMac) {
    rest.cryptoVerified = true;
    rest.integrityStatus = 'verified';
  }
  return rest;
}

async function handleLogin(body, wsStore, env, fetchImpl = globalThis.fetch, req = null) {
  const rawIdentifier = String(body?.username || body?.identifier || '').trim();
  const usernameLower = rawIdentifier.toLowerCase();
  const password = String(body?.password || '');
  if (!usernameLower || !password) {
    return jsonResponse({ ok: false, error: 'Username dan password/PIN wajib diisi.' }, 400);
  }

  const clientIp = String(
    req?.headers?.get?.('x-nf-client-connection-ip') ||
    req?.headers?.get?.('x-forwarded-for')?.split(',')?.[0] ||
    'local'
  ).trim().slice(0, 64);
  const rateKey = `${clientIp}:${usernameLower}`;
  const rateCheck = checkLoginRateLimit(rateKey);
  if (!rateCheck.allowed) {
    const mins = Math.max(1, Math.ceil(rateCheck.retryAfterSec / 60));
    return jsonResponse({
      ok: false,
      error: `Terlalu banyak percobaan login gagal untuk akun ini. Coba lagi dalam ${mins} menit.`
    }, 429);
  }

  const users = await ensureInitialUsers(wsStore, env);
  const idx = users.findIndex((u) => {
    const uName = String(u.username || '').toLowerCase();
    if (uName === usernameLower) return true;
    if (u.authSource === 'simdik_sso') {
      if (u.simdikIdentifier && String(u.simdikIdentifier).toLowerCase() === usernameLower) return true;
      if (u.email && String(u.email).toLowerCase() === usernameLower) return true;
      if (u.nip && String(u.nip).trim() === rawIdentifier) return true;
    }
    return false;
  });
  const matchedLocal = idx >= 0 ? users[idx] : null;

  // 1. Veto Super Admin: akun yang dinonaktifkan di sistem ini ditolak penuh (termasuk akun SSO)
  if (matchedLocal && matchedLocal.active === false) {
    return jsonResponse({ ok: false, error: 'Akun ini dinonaktifkan oleh Administrator.' }, 403);
  }

  // 2. Prioritas Utama: verifikasi password lokal sistem (Super Admin, akun bawaan admin/kepsek/tu, & password override Admin)
  const localPassValid = Boolean(
    matchedLocal
    && matchedLocal.passwordSalt
    && matchedLocal.passwordHash
    && verifyPasswordHash(password, matchedLocal.passwordSalt, matchedLocal.passwordHash)
  );

  let authenticatedUser = null;
  const nowIso = new Date().toISOString();

  if (localPassValid) {
    users[idx] = { ...matchedLocal, lastLoginAt: nowIso };
    await wsStore.setJSON(BLOB_KEYS.USERS, users);
    authenticatedUser = users[idx];
  } else {
    // 3. Proteksi Mutlak Akun Bawaan Sistem (admin / kepsek / tu / kepsek_smp / tu_smp) & Akun Lokal Murni:
    //    Tidak pernah di-override oleh SSO eksternal agar Super Admin memegang kendali penuh password.
    if (isProtectedBuiltInAccount(usernameLower) || (matchedLocal && matchedLocal.authSource !== 'simdik_sso')) {
      recordLoginFailure(rateKey);
      return jsonResponse({ ok: false, error: 'Username atau password salah.' }, 401);
    }

    // 4. Fallback Login SSO SIMDIK (khusus Guru / Staf TU / Kepala Sekolah dari SIMDIK Core)
    const { internal: simdikInternal } = await getSimdikConfigSafe(wsStore, env);
    if (!simdikInternal.configured || !simdikInternal.ssoEnabled) {
      recordLoginFailure(rateKey);
      return jsonResponse({ ok: false, error: 'Username atau password salah.' }, 401);
    }

    const ssoRes = await authenticateViaSimdikSso(wsStore, env, { identifier: rawIdentifier, password }, fetchImpl);
    if (!ssoRes.ok) {
      recordLoginFailure(rateKey);
      const code = ssoRes.status === 403 ? 403 : 401;
      return jsonResponse({ ok: false, error: ssoRes.error || 'Username atau password salah.' }, code);
    }

    const prof = ssoRes.ssoProfile;
    if (isProtectedBuiltInAccount(prof.username)) {
      return jsonResponse({
        ok: false,
        error: `Username sistem "${prof.username}" dilindungi password lokal Super Admin. Gunakan akun sistem bawaan atau NIP/Email pribadi SIMDIK.`
      }, 403);
    }

    const existingSsoIdx = idx >= 0
      ? idx
      : users.findIndex(u =>
          String(u.username || '').toLowerCase() === prof.username
          || (prof.simdikUserId && u.simdikUserId === prof.simdikUserId)
        );
    const existingSso = existingSsoIdx >= 0 ? users[existingSsoIdx] : null;
    if (existingSso && existingSso.active === false) {
      return jsonResponse({ ok: false, error: 'Akun ini dinonaktifkan oleh Administrator.' }, 403);
    }
    if (existingSso && isProtectedBuiltInAccount(existingSso)) {
      return jsonResponse({ ok: false, error: 'Akun bawaan sistem hanya dapat diakses menggunakan password sistem lokal.' }, 403);
    }

    if (existingSso) {
      const keepRole = existingSso.roleCustomizedByAdmin ? existingSso.role : prof.mappedRole;
      const keepUnit = existingSso.roleCustomizedByAdmin
        ? normalizeUserUnitScope(existingSso.unitId, keepRole)
        : normalizeUserUnitScope(prof.mappedUnitId, keepRole);
      users[existingSsoIdx] = {
        ...existingSso,
        displayName: existingSso.roleCustomizedByAdmin ? existingSso.displayName : prof.displayName,
        role: keepRole,
        unitId: keepUnit,
        defaultUnit: keepUnit === 'smp' ? 'smp' : 'smk',
        nip: prof.nip || existingSso.nip || '',
        email: prof.email || existingSso.email || '',
        simdikUserId: prof.simdikUserId || existingSso.simdikUserId || '',
        simdikIdentifier: rawIdentifier,
        authSource: 'simdik_sso',
        updatedAt: nowIso,
        lastLoginAt: nowIso
      };
      authenticatedUser = users[existingSsoIdx];
    } else {
      const assignedUnit = normalizeUserUnitScope(prof.mappedUnitId, prof.mappedRole);
      const createdSsoUser = {
        id: `usr_sso_${Date.now()}_${crypto.randomBytes(2).toString('hex')}`,
        username: prof.username,
        displayName: prof.displayName,
        role: prof.mappedRole,
        unitId: assignedUnit,
        defaultUnit: assignedUnit === 'smp' ? 'smp' : 'smk',
        active: true,
        isDefaultAccount: false,
        authSource: 'simdik_sso',
        simdikUserId: prof.simdikUserId,
        simdikIdentifier: rawIdentifier,
        nip: prof.nip || '',
        email: prof.email || '',
        passwordSalt: '',
        passwordHash: '',
        createdAt: nowIso,
        updatedAt: nowIso,
        lastLoginAt: nowIso
      };
      users.push(createdSsoUser);
      authenticatedUser = createdSsoUser;
    }

    await wsStore.setJSON(BLOB_KEYS.USERS, users);
  }

  clearLoginFailures(rateKey);
  const secret = await resolveServerHmacSecret(wsStore, env);
  const token = signSessionToken(authenticatedUser, secret);
  const unitInfo = resolveRequestUnit(authenticatedUser, body?.unit || body?.unitId || '');
  const activeUnitId = unitInfo.ok
    ? unitInfo.unitId
    : (authenticatedUser.unitId === 'smp' ? 'smp' : 'smk');
  const [permissions, { publicStatus }, { publicStatus: simdikStatus }] = await Promise.all([
    getEffectivePermissions(wsStore, activeUnitId),
    getDriveConfigSafe(wsStore, env),
    getSimdikConfigSafe(wsStore, env)
  ]);

  return jsonResponse({
    ok: true,
    token,
    unitId: activeUnitId,
    availableUnits: normalizeUserUnitScope(authenticatedUser.unitId, authenticatedUser.role) === 'all' ? ['smk', 'smp'] : [activeUnitId],
    user: sanitizePublicUser(authenticatedUser),
    permissions,
    driveStatus: publicStatus,
    simdikStatus
  }, 200);
}

const VAULT_EXTERNAL_DETAIL_THRESHOLD = 22_000;

function compactVaultEntryForIndex(item, fallbackUnitId = 'smk') {
  if (!item || typeof item !== 'object') return { summary: item, detail: null };
  const cleanedDoc = item.document ? stripRedundantSchoolMediaFromDoc(item.document) : null;
  const cleanedVersions = Array.isArray(item.versionHistory)
    ? item.versionHistory.map((v) => (v && typeof v === 'object'
        ? { ...v, ...(v.document ? { document: stripRedundantSchoolMediaFromDoc(v.document) } : {}) }
        : v))
    : [];
  const cleanItem = {
    ...item,
    ...(cleanedDoc ? { document: cleanedDoc } : {}),
    ...(cleanedVersions.length > 0 ? { versionHistory: cleanedVersions } : {})
  };
  const approxLen = JSON.stringify(cleanItem).length;
  if (approxLen <= VAULT_EXTERNAL_DETAIL_THRESHOLD && !cleanItem.hasExternalDetail) {
    return { summary: cleanItem, detail: null };
  }
  const hasRealContent = Boolean(cleanItem.document || cleanItem.smartPagesSnapshot?.pages?.length || cleanItem.uploadedDocx?.paragraphs?.length);
  const summary = {
    id: cleanItem.id,
    name: cleanItem.name,
    category: cleanItem.category,
    letterType: cleanItem.letterType,
    typeCode: cleanItem.typeCode,
    title: cleanItem.title,
    perihal: cleanItem.perihal,
    targetPerson: cleanItem.targetPerson,
    nomorSurat: cleanItem.nomorSurat,
    tanggalSurat: cleanItem.tanggalSurat,
    summary: cleanItem.summary,
    searchText: cleanItem.searchText,
    aiSummary: cleanItem.aiSummary,
    tags: cleanItem.tags,
    unitId: cleanItem.unitId || fallbackUnitId,
    targetUnitId: cleanItem.targetUnitId,
    editorKind: cleanItem.editorKind,
    preferSmartCanvas: Boolean(cleanItem.preferSmartCanvas),
    isMasterTemplate: Boolean(cleanItem.isMasterTemplate),
    isLockedTemplate: Boolean(cleanItem.isLockedTemplate),
    isAiReference: Boolean(cleanItem.isAiReference),
    createdAt: cleanItem.createdAt,
    updatedAt: cleanItem.updatedAt,
    versionCount: cleanedVersions.length || Number(cleanItem.versionCount) || 1,
    versionHistory: cleanedVersions.slice(-8).map((v) => ({
      id: v?.id,
      versionId: v?.versionId,
      savedAt: v?.savedAt,
      label: v?.label,
      note: v?.note
    })),
    ...(cleanItem.uploadedDocx ? {
      uploadedDocx: {
        fileName: cleanItem.uploadedDocx.fileName,
        parsedMeta: cleanItem.uploadedDocx.parsedMeta,
        targetUnitId: cleanItem.uploadedDocx.targetUnitId
      }
    } : {}),
    document: null,
    smartPagesSnapshot: null,
    hasExternalDetail: true
  };
  const detail = hasRealContent ? {
    id: cleanItem.id,
    unitId: cleanItem.unitId || fallbackUnitId,
    document: cleanedDoc,
    smartPagesSnapshot: cleanItem.smartPagesSnapshot || null,
    versionHistory: cleanedVersions,
    ...(cleanItem.uploadedDocx ? { uploadedDocx: cleanItem.uploadedDocx } : {})
  } : null;
  return { summary, detail };
}

function compactOutgoingEntryForList(item) {
  if (!item || typeof item !== 'object') return item;
  const out = { ...item };
  if (out.documentSnapshot && typeof out.documentSnapshot === 'object') {
    const cleanSnapDoc = stripRedundantSchoolMediaFromDoc(out.documentSnapshot);
    if (Array.isArray(cleanSnapDoc.blocks) && out.qrDataUrl) {
      cleanSnapDoc.blocks = cleanSnapDoc.blocks.map((blk) => {
        if (blk?.type === 'letterSignature' && typeof blk.qrImage === 'string' && blk.qrImage.length > 512) {
          return { ...blk, qrImage: '' };
        }
        return blk;
      });
    }
    out.documentSnapshot = cleanSnapDoc;
  }
  if (out.uploadedDocx && typeof out.uploadedDocx === 'object' && typeof out.uploadedDocx.rawBytesBase64 === 'string' && out.uploadedDocx.rawBytesBase64.length > 1024) {
    out.uploadedDocx = {
      ...out.uploadedDocx,
      rawBytesBase64: '',
      hasExternalBytes: true
    };
  }
  if (out.smartPagesSnapshot && typeof out.smartPagesSnapshot === 'object') {
    const snapStrLen = JSON.stringify(out.smartPagesSnapshot).length;
    if (out.hasExternalSnapshot || snapStrLen > 32_000) {
      out.snapshotPageCount = out.snapshotPageCount || (Array.isArray(out.smartPagesSnapshot.pages) ? out.smartPagesSnapshot.pages.length : 1);
      out.hasExternalSnapshot = true;
      out.smartPagesSnapshot = null;
    }
  }
  return out;
}

async function handleBootstrap(user, unitId, wsStore, env, { explicitUnit = '' } = {}) {
  const defaults = getUnitDefaultsSnapshot(unitId);
  const shouldMergeLegacySmp = unitId === 'smk' && (!explicitUnit || normalizeUserUnitScope(user.unitId, user.role) === 'all');
  const [
    storedSchoolProfile,
    storedKopGallery,
    letterVault,
    apiVault,
    agendaBook,
    outgoingList,
    incomingList,
    generalDocsList,
    generalDocFoldersList,
    studentCasesList,
    permissions,
    users,
    driveCfg,
    simdikCfg,
    syncMeta,
    privateWorkspace,
    legacySmpProfile,
    legacySmpKop,
    legacySmpVault,
    legacySmpOutgoing,
    legacySmpIncoming,
    legacySmpGeneralDocs,
    legacySmpCases
  ] = await Promise.all([
    getUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.KOP_GALLERY, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, { type: 'json' }),
    wsStore.get(BLOB_KEYS.API_VAULT, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.AGENDA_BOOK, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.INCOMING_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOC_FOLDERS, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.STUDENT_CASES, { type: 'json' }),
    getEffectivePermissions(wsStore, unitId),
    user.role === 'admin' ? ensureInitialUsers(wsStore, env) : Promise.resolve(null),
    getDriveConfigSafe(wsStore, env),
    getSimdikConfigSafe(wsStore, env),
    getSyncMeta(wsStore, unitId),
    getPrivateWorkspace(wsStore, unitId, user.id),
    shouldMergeLegacySmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' }) : Promise.resolve(null),
    shouldMergeLegacySmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.KOP_GALLERY, { type: 'json' }) : Promise.resolve(null),
    shouldMergeLegacySmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.LETTER_VAULT, { type: 'json' }) : Promise.resolve(null),
    shouldMergeLegacySmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.OUTGOING_LIST, { type: 'json' }) : Promise.resolve(null),
    shouldMergeLegacySmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.INCOMING_LIST, { type: 'json' }) : Promise.resolve(null),
    shouldMergeLegacySmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' }) : Promise.resolve(null),
    shouldMergeLegacySmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.STUDENT_CASES, { type: 'json' }) : Promise.resolve(null)
  ]);

  let schoolProfile = storedSchoolProfile || defaults.schoolProfile;
  if (shouldMergeLegacySmp && legacySmpProfile && typeof legacySmpProfile === 'object') {
    const {
      smpProfile: _dropNestedSmp,
      smkProfile: _dropNestedSmk,
      ...cleanLegacySmp
    } = legacySmpProfile;
    const prevSmp = (schoolProfile.smpProfile && typeof schoolProfile.smpProfile === 'object')
      ? schoolProfile.smpProfile
      : {};
    const mergedSmp = {
      ...cleanLegacySmp,
      ...prevSmp,
      principalSignatureImage: prevSmp.principalSignatureImage || schoolProfile.smpPrincipalSignatureImage || cleanLegacySmp.principalSignatureImage || '',
      signatureUpdatedAt: prevSmp.signatureUpdatedAt || schoolProfile.smpSignatureUpdatedAt || cleanLegacySmp.signatureUpdatedAt || '',
      kopImage: prevSmp.kopImage || cleanLegacySmp.kopImage || ''
    };
    schoolProfile = normalizeSchoolProfileNaming({
      ...schoolProfile,
      smpProfile: mergedSmp,
      smpPrincipalSignatureImage: mergedSmp.principalSignatureImage,
      smpSignatureUpdatedAt: mergedSmp.signatureUpdatedAt
    });
  }

  const baseKopList = (Array.isArray(storedKopGallery) && storedKopGallery.length > 0)
    ? storedKopGallery
    : defaults.kopGallery;
  const unifiedDefaults = getDefaultKopGalleryForUnit(unitId);
  const kopGallery = mergeCollectionById(
    baseKopList,
    [...(Array.isArray(legacySmpKop) ? legacySmpKop : []), ...unifiedDefaults]
  );

  const mergedVault = shouldMergeLegacySmp
    ? (() => {
        const primary = Array.isArray(letterVault) ? letterVault : [];
        const smpOnly = Array.isArray(legacySmpVault)
          ? legacySmpVault.filter(v => v && !String(v.id || '').startsWith('vault-ref-')).map(v => ({ ...v, unitId: v.unitId || 'smp' }))
          : [];
        if (primary.length === 0 && smpOnly.length === 0) return null;
        return mergeCollectionByNewest(primary, smpOnly);
      })()
    : (Array.isArray(letterVault) ? letterVault : null);

  const activeUsersSummary = user.role === 'admin'
    ? (users || []).map(sanitizePublicUser)
    : undefined;

  const rawOutgoing = shouldMergeLegacySmp
    ? mergeCollectionById(
        Array.isArray(outgoingList) ? outgoingList : [],
        (Array.isArray(legacySmpOutgoing) ? legacySmpOutgoing : []).map(i => ({ ...i, unitId: i?.unitId || 'smp' }))
      )
    : (Array.isArray(outgoingList) ? outgoingList : []);
  const rawIncoming = shouldMergeLegacySmp
    ? mergeCollectionById(
        Array.isArray(incomingList) ? incomingList : [],
        (Array.isArray(legacySmpIncoming) ? legacySmpIncoming : []).map(i => ({ ...i, unitId: i?.unitId || 'smp' }))
      )
    : (Array.isArray(incomingList) ? incomingList : []);
  const rawGeneralDocs = shouldMergeLegacySmp
    ? mergeCollectionById(
        Array.isArray(generalDocsList) ? generalDocsList : [],
        (Array.isArray(legacySmpGeneralDocs) ? legacySmpGeneralDocs : []).map(d => ({ ...d, unitId: d?.unitId || 'smp' }))
      )
    : (Array.isArray(generalDocsList) ? generalDocsList : []);
  const rawStudentCases = shouldMergeLegacySmp
    ? mergeCollectionById(
        Array.isArray(studentCasesList) ? studentCasesList : [],
        (Array.isArray(legacySmpCases) ? legacySmpCases : []).map(c => ({ ...c, unitId: c?.unitId || 'smp' }))
      )
    : (Array.isArray(studentCasesList) ? studentCasesList : []);

  const sortedOutgoing = sortOutgoingList(rawOutgoing).map(compactOutgoingEntryForList);
  const sortedIncoming = sortIncomingLetters(rawIncoming, 'newest');
  const sortedGeneralDocs = filterAndSortGeneralDocs(rawGeneralDocs, { sortBy: 'newest' });
  const pendingAccCount = sortedOutgoing.filter(i => i?.verificationStatus === 'pending_acc' || i?.accStatus === 'pending').length;
  const compactVault = Array.isArray(mergedVault)
    ? mergedVault.map(v => compactVaultEntryForIndex(v, v?.unitId || unitId).summary)
    : null;
  const compactKopGallery = Array.isArray(kopGallery)
    ? kopGallery
    : kopGallery;
  const compactSchoolProfile = schoolProfile && typeof schoolProfile === 'object'
    ? schoolProfile
    : schoolProfile;

  return jsonResponse({
    ok: true,
    unitId,
    availableUnits: normalizeUserUnitScope(user.unitId, user.role) === 'all' ? ['smk', 'smp'] : [unitId],
    user: sanitizePublicUser(user),
    permissions,
    driveStatus: driveCfg.publicStatus,
    simdikStatus: simdikCfg.publicStatus,
    syncRev: syncMeta.rev,
    pendingAccCount,
    users: activeUsersSummary,
    privateWorkspace: privateWorkspace || null,
    workspace: {
      unitId,
      schoolProfile: compactSchoolProfile,
      kopGallery: compactKopGallery,
      letterVault: compactVault,
      apiVault: apiVault?.items ? apiVault : null,
      agendaBook: Array.isArray(agendaBook) ? agendaBook : null,
      outgoingLetters: sortedOutgoing,
      incomingLetters: sortedIncoming,
      generalDocuments: sortedGeneralDocs,
      generalDocFolders: Array.isArray(generalDocFoldersList) ? generalDocFoldersList : [],
      studentCases: rawStudentCases
    },
    syncedAt: new Date().toISOString()
  }, 200);
}

async function handleSaveState(user, unitId, body, wsStore, env, fetchImpl) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const defaults = getUnitDefaultsSnapshot(unitId);
  const savedKeys = [];

  if (body.schoolProfile && typeof body.schoolProfile === 'object') {
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, {
      ...body.schoolProfile,
      unitId,
      schoolCode: body.schoolProfile.schoolCode || defaults.schoolProfile.schoolCode,
      updatedAt: new Date().toISOString(),
      updatedBy: user.username
    });
    savedKeys.push('schoolProfile');
  }

  if (Array.isArray(body.kopGallery)) {
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.KOP_GALLERY, body.kopGallery);
    savedKeys.push('kopGallery');

    if (body.syncDriveItem && body.syncDriveItem.type === 'kop') {
      await callGasBridge(wsStore, env, 'archive_kop', {
        unitId,
        schoolName: defaults.schoolProfile.schoolName,
        item: body.syncDriveItem.item,
        actorUsername: user.username
      }, fetchImpl);
    }
  }

  let incomingLetterVault = null;
  try {
    incomingLetterVault = await decodeIncomingLetterVaultFromBody(unitId, body, wsStore);
  } catch (err) {
    return jsonResponse({ ok: false, error: err?.message || 'Gagal membaca payload Gudang Surat.' }, 400);
  }

  let savedVaultList = null;
  if (Array.isArray(incomingLetterVault)) {
    const cleanIncoming = incomingLetterVault
      .filter(v => v && typeof v === 'object')
      .map(({ pendingVaultSync, ...rest }) => rest);
    const existing = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, { type: 'json' })) || [];
    const existingById = new Map(existing.filter(v => v?.id).map(v => [v.id, v]));
    const deletedSet = new Set(Array.isArray(body.deletedIds) ? body.deletedIds : []);
    const mergedVault = body.replaceLetterVault
      ? cleanIncoming.filter(v => !deletedSet.has(v.id))
      : mergeCollectionById(existing, cleanIncoming, body.deletedIds || []);

    const isUnifiedAdmin = normalizeUserUnitScope(user.unitId, user.role) === 'all';
    const otherUnit = unitId === 'smp' ? 'smk' : 'smp';
    const legacyOtherVault = isUnifiedAdmin
      ? ((await getUnitBlob(wsStore, otherUnit, BLOB_KEYS.LETTER_VAULT, { type: 'json' })) || [])
      : [];
    const legacyOtherById = new Map(legacyOtherVault.filter(v => v?.id).map(v => [v.id, v]));

    const compactedVault = [];
    const detailWrites = [];
    for (const entry of mergedVault) {
      if (!entry || !entry.id) continue;
      // Jika klien mengirim item ringkas (hasExternalDetail tanpa isi dokumen), pertahankan isi dari blob/existing
      if (entry.hasExternalDetail && !entry.document && !entry.smartPagesSnapshot?.pages?.length && !entry.uploadedDocx?.paragraphs?.length) {
        let prevFull = existingById.get(entry.id) || legacyOtherById.get(entry.id) || null;
        if (!prevFull || (!prevFull.document && !prevFull.smartPagesSnapshot?.pages?.length)) {
          const extPrimary = await getUnitBlob(wsStore, unitId, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${entry.id}`, { type: 'json' });
          const extOther = (!extPrimary && isUnifiedAdmin)
            ? await getUnitBlob(wsStore, otherUnit, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${entry.id}`, { type: 'json' })
            : null;
          if (extPrimary || extOther) prevFull = { ...(prevFull || {}), ...(extPrimary || extOther) };
        }
        if (prevFull && (prevFull.document || prevFull.smartPagesSnapshot?.pages?.length)) {
          const { summary, detail } = compactVaultEntryForIndex({
            ...prevFull,
            ...entry,
            document: prevFull.document,
            smartPagesSnapshot: prevFull.smartPagesSnapshot,
            versionHistory: prevFull.versionHistory,
            uploadedDocx: prevFull.uploadedDocx
          }, entry.unitId || unitId);
          compactedVault.push(summary);
          if (detail) detailWrites.push(setUnitBlob(wsStore, unitId, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${entry.id}`, detail));
        } else {
          compactedVault.push(entry);
        }
        continue;
      }
      const { summary, detail } = compactVaultEntryForIndex(entry, entry.unitId || unitId);
      compactedVault.push(summary);
      if (detail) {
        detailWrites.push(setUnitBlob(wsStore, unitId, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${entry.id}`, detail));
      }
    }
    if (detailWrites.length > 0) {
      await Promise.all(detailWrites);
    }
    for (const delId of deletedSet) {
      try { await deleteUnitBlob(wsStore, unitId, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${delId}`); } catch {}
    }

    savedVaultList = compactedVault;
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, savedVaultList);

    if (unitId === 'smk' && normalizeUserUnitScope(user.unitId, user.role) === 'all') {
      const legacySmp = await getUnitBlob(wsStore, 'smp', BLOB_KEYS.LETTER_VAULT, { type: 'json' });
      if (Array.isArray(legacySmp) && legacySmp.length > 0) {
        const mergedById = new Map(savedVaultList.filter(v => v?.id).map(v => [v.id, v]));
        let smpChanged = false;
        const nextSmp = [];
        for (const smpItem of legacySmp) {
          if (!smpItem?.id || deletedSet.has(smpItem.id)) {
            smpChanged = true;
            continue;
          }
          const updatedMatch = mergedById.get(smpItem.id);
          const smpTs = Date.parse(smpItem.updatedAt || smpItem.createdAt || '') || 0;
          const nextTs = Date.parse(updatedMatch?.updatedAt || updatedMatch?.createdAt || '') || 0;
          if (updatedMatch && nextTs > smpTs) {
            nextSmp.push({ ...updatedMatch, unitId: smpItem.unitId || updatedMatch.unitId || 'smp' });
            smpChanged = true;
          } else {
            nextSmp.push(smpItem);
          }
        }
        if (smpChanged) {
          await setUnitBlob(wsStore, 'smp', BLOB_KEYS.LETTER_VAULT, nextSmp);
        }
      }
    }

    savedKeys.push('letterVault');
  }

  if (Array.isArray(body.apiVault)) {
    if (user.role === 'tu' && permissions.allowTuManageApiVault === false) {
      return jsonResponse({ ok: false, error: 'Akses pengelolaan Gudang API oleh TU dinonaktifkan oleh Admin.' }, 403);
    }
    const existingApi = await wsStore.get(BLOB_KEYS.API_VAULT, { type: 'json' });
    let nextVault;
    if (body.replaceApiVault) {
      const nextActiveId = body.activeApiId || body.apiVault.find(i => i.isActive)?.id || body.apiVault[0]?.id || 'gemini-auto';
      nextVault = {
        activeApiId: nextActiveId,
        items: body.apiVault.map(item => ({ ...item, isActive: item.id === nextActiveId })),
        updatedAt: new Date().toISOString()
      };
    } else {
      nextVault = mergeApiVaultData(existingApi, body.apiVault, body.activeApiId || '');
    }
    await wsStore.setJSON(BLOB_KEYS.API_VAULT, nextVault);
    savedKeys.push('apiVault');
  }

  if (Array.isArray(body.agendaBook)) {
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.AGENDA_BOOK, body.agendaBook);
    savedKeys.push('agendaBook');
  }

  let syncMeta = null;
  if (savedKeys.length > 0) {
    syncMeta = await bumpSyncMeta(wsStore, `save:${savedKeys.join(',')}`, null, unitId);
  }

  if (Array.isArray(savedVaultList) && body.syncDriveItem?.type === 'vault' && body.syncDriveItem?.item?.id) {
    try {
      const gasRes = await callGasBridge(wsStore, env, 'archive_vault', {
        unitId,
        schoolName: defaults.schoolProfile.schoolName,
        item: body.syncDriveItem.item,
        docxBase64: body.syncDriveItem.docxBase64 || '',
        actorUsername: user.username
      }, fetchImpl, { timeoutMs: 6000 });
      if (gasRes?.ok) {
        const updatedVault = savedVaultList.map(v => (
          v.id === body.syncDriveItem.item.id
            ? { ...v, driveFileId: gasRes.data.driveFileId, driveUrl: gasRes.data.driveUrl, driveSynced: true }
            : v
        ));
        await setUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, updatedVault);
      }
    } catch {}
  }

  return jsonResponse({
    ok: true,
    unitId,
    savedKeys,
    syncRev: syncMeta?.rev,
    syncedAt: new Date().toISOString()
  }, 200);
}

async function handleMigrateLocal(user, unitId, body, wsStore) {
  const existingOutgoing = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, { type: 'json' })) || [];
  const incomingOutgoing = Array.isArray(body.outgoingLetters) ? body.outgoingLetters : [];
  const mergedOutgoing = sortOutgoingList(mergeCollectionById(existingOutgoing, incomingOutgoing));
  if (incomingOutgoing.length > 0) {
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, mergedOutgoing);
  }

  const existingVault = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, { type: 'json' })) || [];
  const incomingVault = Array.isArray(body.letterVault) ? body.letterVault : [];
  const mergedVault = mergeCollectionById(existingVault, incomingVault);
  if (incomingVault.length > 0) {
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, mergedVault);
  }

  const existingKop = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.KOP_GALLERY, { type: 'json' })) || [];
  const incomingKop = Array.isArray(body.kopGallery) ? body.kopGallery : [];
  const mergedKop = mergeCollectionById(existingKop, incomingKop);
  if (incomingKop.length > 0) {
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.KOP_GALLERY, mergedKop);
  }

  const existingApi = await wsStore.get(BLOB_KEYS.API_VAULT, { type: 'json' });
  const incomingApi = Array.isArray(body.apiVault) ? body.apiVault : [];
  const mergedApi = incomingApi.length > 0
    ? mergeApiVaultData(existingApi, incomingApi, body.activeApiId || '')
    : existingApi;
  if (incomingApi.length > 0) {
    await wsStore.setJSON(BLOB_KEYS.API_VAULT, mergedApi);
  }

  const existingProfile = await getUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' });
  if (!existingProfile && body.schoolProfile) {
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, {
      ...body.schoolProfile,
      unitId,
      migratedBy: user.username,
      updatedAt: new Date().toISOString()
    });
  }

  const syncMeta = await bumpSyncMeta(wsStore, 'migrate_local', mergedOutgoing, unitId);

  return jsonResponse({
    ok: true,
    unitId,
    syncRev: syncMeta.rev,
    counts: {
      outgoingLetters: mergedOutgoing.length,
      letterVault: mergedVault.length,
      kopGallery: mergedKop.length,
      apiVault: mergedApi?.items?.length || 0
    }
  }, 200);
}

async function decodeBase64JsonPayload(unitId, { uploadId = '', totalChunks = 0, encoding = 'gzip_b64', gzipB64 = '' } = {}, wsStore = null) {
  if (uploadId && Number(totalChunks) > 0 && wsStore) {
    const joined = await resolveIncomingBase64FromBodyOrChunks(unitId, { uploadId, totalChunks }, wsStore);
    if (joined) {
      const buf = Buffer.from(joined, 'base64');
      const jsonStr = encoding === 'raw_b64'
        ? buf.toString('utf8')
        : zlib.gunzipSync(buf).toString('utf8');
      return JSON.parse(jsonStr);
    }
  }
  if (typeof gzipB64 === 'string' && gzipB64.trim()) {
    const buf = Buffer.from(gzipB64.trim(), 'base64');
    return JSON.parse(zlib.gunzipSync(buf).toString('utf8'));
  }
  return null;
}

async function decodeOutgoingSmartSnapshotFromEntry(unitId, entry = {}, wsStore = null) {
  const decoded = await decodeBase64JsonPayload(unitId, {
    uploadId: entry.snapshotUploadId,
    totalChunks: entry.snapshotTotalChunks,
    encoding: entry.snapshotEncoding,
    gzipB64: entry.compressedSnapshotGzipB64
  }, wsStore);
  if (decoded && typeof decoded === 'object') return decoded;
  return (entry.smartPagesSnapshot && typeof entry.smartPagesSnapshot === 'object')
    ? entry.smartPagesSnapshot
    : null;
}

async function decodeIncomingLetterVaultFromBody(unitId, body = {}, wsStore = null) {
  if (Array.isArray(body.letterVault)) return body.letterVault;
  const hasEncoded = Boolean(
    (body.letterVaultUploadId && Number(body.letterVaultTotalChunks) > 0)
    || (typeof body.compressedLetterVaultGzipB64 === 'string' && body.compressedLetterVaultGzipB64.trim())
  );
  if (!hasEncoded) return null;
  const decoded = await decodeBase64JsonPayload(unitId, {
    uploadId: body.letterVaultUploadId,
    totalChunks: body.letterVaultTotalChunks,
    encoding: body.letterVaultEncoding,
    gzipB64: body.compressedLetterVaultGzipB64
  }, wsStore);
  if (!Array.isArray(decoded)) {
    throw new Error('Format daftar Gudang Surat tidak valid.');
  }
  return decoded;
}

async function findOutgoingItemWithUnit(wsStore, user, fallbackUnitId, itemId) {
  const cleanId = String(itemId || '').trim();
  const matchPredicate = (i) => i && (i.id === cleanId || (i.verificationId && i.verificationId === cleanId));
  const list = (await getUnitBlob(wsStore, fallbackUnitId, BLOB_KEYS.OUTGOING_LIST, { type: 'json' })) || [];
  const direct = list.find(matchPredicate);
  if (direct) {
    return { target: direct, targetUnitId: fallbackUnitId, list };
  }
  if (normalizeUserUnitScope(user?.unitId, user?.role) === 'all') {
    const otherUnit = fallbackUnitId === 'smp' ? 'smk' : 'smp';
    const otherList = (await getUnitBlob(wsStore, otherUnit, BLOB_KEYS.OUTGOING_LIST, { type: 'json' })) || [];
    const otherMatch = otherList.find(matchPredicate);
    if (otherMatch) {
      return { target: otherMatch, targetUnitId: otherUnit, list: otherList };
    }
  }
  return { target: null, targetUnitId: fallbackUnitId, list };
}

async function handleGetOutgoingDetail(user, unitId, url, wsStore) {
  const itemId = String(url.searchParams.get('id') || '').trim();
  if (!itemId) {
    return jsonResponse({ ok: false, error: 'ID arsip Surat Keluar tidak ditemukan.' }, 400);
  }
  const { target, targetUnitId } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }
  let snap = target.smartPagesSnapshot || null;
  if (!snap?.pages?.length && target.hasExternalSnapshot) {
    snap = await getUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${target.id}`, { type: 'json' });
  }
  let archivedPdfRec = null;
  if (target.hasArchivedPdf) {
    archivedPdfRec = await getUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_PDF_PREFIX}${target.id}`, { type: 'json' });
  }
  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: {
      ...target,
      smartPagesSnapshot: snap || target.smartPagesSnapshot || null,
      ...(archivedPdfRec?.pdfBase64 ? {
        archivedPdfBase64: archivedPdfRec.pdfBase64,
        archivedPdfFileName: archivedPdfRec.fileName || target.archivedPdfFileName || '',
        archivedPdfPageCount: Number(archivedPdfRec.pageCount || target.archivedPdfPageCount) || 1,
        archivedPdfSizeBytes: Number(archivedPdfRec.sizeBytes || target.archivedPdfSizeBytes) || 0
      } : {})
    }
  }, 200);
}

async function handleGetVaultDetail(user, unitId, url, wsStore) {
  const itemId = String(url.searchParams.get('id') || '').trim();
  if (!itemId) {
    return jsonResponse({ ok: false, error: 'ID dokumen Gudang Surat tidak ditemukan.' }, 400);
  }
  const canUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  const unitsToCheck = canUnified
    ? [unitId, unitId === 'smp' ? 'smk' : 'smp']
    : [unitId];

  for (const uCheck of unitsToCheck) {
    const detail = await getUnitBlob(wsStore, uCheck, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${itemId}`, { type: 'json' });
    if (detail && typeof detail === 'object') {
      return jsonResponse({ ok: true, unitId: uCheck, item: detail }, 200);
    }
  }
  for (const uCheck of unitsToCheck) {
    const list = (await getUnitBlob(wsStore, uCheck, BLOB_KEYS.LETTER_VAULT, { type: 'json' })) || [];
    const match = list.find(v => v?.id === itemId) || null;
    if (match) {
      return jsonResponse({ ok: true, unitId: uCheck, item: match }, 200);
    }
  }
  return jsonResponse({ ok: false, error: 'Dokumen Gudang Surat tidak ditemukan.' }, 404);
}

async function handleRecordOutgoing(user, unitId, body, wsStore, verifyStore, env, fetchImpl) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const defaults = getUnitDefaultsSnapshot(unitId);
  const authorizeSah = Boolean(body.authorizeSah);
  const requestAcc = Boolean(body.requestAcc) && !authorizeSah;
  const requestedSignerRole = String(body.signerRole || 'kepala_sekolah').trim();
  const requestNote = String(body.requestNote || '').trim().slice(0, 240);

  let roleCheck = { allowed: true, delegated: false };
  if (authorizeSah) {
    roleCheck = canUserUseSignerRole(user, permissions, requestedSignerRole);
    if (!roleCheck.allowed) {
      return jsonResponse({ ok: false, error: roleCheck.reason }, 403);
    }
  }

  const entry = body.entry || {};
  const year = String(entry.year || new Date().getFullYear());
  const existingList = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, { type: 'json' })) || [];
  const existingById = entry.id ? existingList.find(i => i.id === entry.id) : null;
  const claimedSeq = existingById?.sequenceNumber
    ? Number(existingById.sequenceNumber)
    : await claimNextOutgoingSequence(wsStore, existingList, year, Number(entry.sequenceNumber) || 0, unitId);
  const isCombinedMailMerge = Boolean(entry.isCombinedMailMerge);
  const finalNomor = isCombinedMailMerge && entry.nomorSurat
    ? String(entry.nomorSurat).trim()
    : syncNomorSequence(entry.nomorSurat, claimedSeq);

  let resolvedSnapshot = null;
  try {
    resolvedSnapshot = await decodeOutgoingSmartSnapshotFromEntry(unitId, entry, wsStore);
  } catch (snapErr) {
    return jsonResponse({ ok: false, error: `Gagal memproses lampiran halaman surat: ${snapErr?.message || 'corrupt snapshot'}` }, 400);
  }

  const snapshot = entry.documentSnapshot ? JSON.parse(JSON.stringify(entry.documentSnapshot)) : null;
  const resolvedQrPlacement = (entry.qrPlacement && typeof entry.qrPlacement === 'object')
    ? entry.qrPlacement
    : (snapshot?.qrPlacement && typeof snapshot.qrPlacement === 'object' ? snapshot.qrPlacement : null);
  if (snapshot && resolvedQrPlacement) {
    snapshot.qrPlacement = resolvedQrPlacement;
  }
  if (!isCombinedMailMerge && snapshot && Array.isArray(snapshot.blocks)) {
    const titleBlk = snapshot.blocks.find(b => b?.type === 'letterTitle');
    if (titleBlk) titleBlk.nomor = `Nomor: ${finalNomor}`;
  }

  const nowIso = new Date().toISOString();
  let cloudSynced = false;
  let verificationRecord = null;
  const payload = body.verificationPayload ? { ...body.verificationPayload } : null;
  const letterUnitId = resolveOutgoingLetterUnit({
    entry,
    payload,
    schoolProfile: body.schoolProfile,
    fallbackUnitId: unitId
  });
  const storedWorkspaceSchool = await getUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' });
  const effectiveUnitSchool = await resolveEffectiveUnitSchool(wsStore, unitId, letterUnitId, storedWorkspaceSchool, body.schoolProfile, defaults);

  if ((authorizeSah || (isCombinedMailMerge && entry.isVerifiedSah)) && payload?.verificationId) {
    payload.sequenceNumber = claimedSeq;
    payload.nomorSurat = finalNomor;
    payload.unitId = letterUnitId;
    if (!payload.schoolName) payload.schoolName = effectiveUnitSchool.schoolName;
    if (!payload.schoolNpsn && effectiveUnitSchool.npsn) payload.schoolNpsn = effectiveUnitSchool.npsn;
    if (!payload.principalName) payload.principalName = effectiveUnitSchool.principalName;
    const isSertPayload = String(payload.typeCode || '').toUpperCase() === 'SERT';
    if (!isSertPayload && !payload.signerSignatureImage && (payload.signerRole || requestedSignerRole) !== 'tata_usaha') {
      payload.signerSignatureImage = sanitizeSignatureDataUrl(effectiveUnitSchool?.principalSignatureImage || '');
    }
    if (isSertPayload) {
      payload.signerSignatureImage = '';
    }
    if (Array.isArray(payload.details)) {
      payload.details = payload.details.map(d => (
        (d?.label === 'Nomor Surat Resmi' || d?.label === 'Nomor Sertifikat Resmi') ? { ...d, value: finalNomor } : d
      ));
    }
    const pubRec = buildPublicVerificationRecord(payload, user, authorizeSah ? roleCheck.delegated : Boolean(entry.delegatedByKepsek));
    pubRec.unitId = letterUnitId;
    try {
      const hmacSecret = await resolveServerHmacSecret(wsStore, env);
      const seal = computeVerificationSeal(pubRec, hmacSecret);
      pubRec.docFingerprint = seal.docFingerprint;
      if (seal.signatureMac) pubRec.signatureMac = seal.signatureMac;
    } catch {}
    const existingVer = await verifyStore.get(pubRec.verificationId, { type: 'json' });
    if (existingVer && existingVer.manageHash && pubRec.manageHash && existingVer.manageHash === pubRec.manageHash) {
      await verifyStore.setJSON(pubRec.verificationId, {
        ...pubRec,
        issuedAt: existingVer.issuedAt || pubRec.issuedAt
      });
    } else {
      await verifyStore.setJSON(pubRec.verificationId, pubRec, { onlyIfNew: true });
    }
    verificationRecord = stripVerificationSecrets(pubRec);
    cloudSynced = true;
  }

  const combinedAlreadyAuthorized = isCombinedMailMerge && Boolean(entry.isVerifiedSah);
  const {
    compressedSnapshotGzipB64: _dropGz,
    snapshotUploadId: _dropUpId,
    snapshotTotalChunks: _dropChunks,
    snapshotEncoding: _dropEnc,
    document: _dropDupDoc,
    ...cleanEntry
  } = entry;

  let resolvedPdfB64 = '';
  try {
    resolvedPdfB64 = await resolveIncomingBase64FromBodyOrChunks(unitId, {
      fileBase64: body.pdfBase64,
      uploadId: body.pdfUploadId,
      totalChunks: body.pdfTotalChunks
    }, wsStore);
  } catch (pdfErr) {
    return jsonResponse({ ok: false, error: `Gagal memproses arsip PDF: ${pdfErr?.message || 'corrupt pdf'}` }, 400);
  }
  const archiveFormat = (body.archiveFormat === 'pdf' || entry.archiveFormat === 'pdf' || Boolean(resolvedPdfB64)) ? 'pdf' : 'docx';
  const pdfMeta = body.archivedPdfMeta && typeof body.archivedPdfMeta === 'object' ? body.archivedPdfMeta : {};

  const finalItemId = cleanEntry.id || `out-${Date.now()}-${crypto.randomBytes(3).toString('hex')}`;
  const snapshotSizeEstimate = resolvedSnapshot ? JSON.stringify(resolvedSnapshot).length : 0;
  const shouldExternalizeSnap = Boolean(resolvedSnapshot && (isCombinedMailMerge || snapshotSizeEstimate > 80_000));
  if (shouldExternalizeSnap) {
    await setUnitBlob(wsStore, unitId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${finalItemId}`, resolvedSnapshot);
  }
  if (resolvedPdfB64) {
    await setUnitBlob(wsStore, unitId, `${BLOB_KEYS.OUTGOING_PDF_PREFIX}${finalItemId}`, {
      pdfBase64: resolvedPdfB64,
      fileName: String(pdfMeta.fileName || cleanEntry.archivedPdfFileName || `${finalItemId}.pdf`).slice(0, 180),
      pageCount: Number(pdfMeta.pageCount || cleanEntry.archivedPdfPageCount) || 1,
      sizeBytes: Number(pdfMeta.sizeBytes || cleanEntry.archivedPdfSizeBytes) || 0,
      updatedAt: nowIso
    });
  }

  const finalItem = {
    ...cleanEntry,
    unitId: letterUnitId,
    id: finalItemId,
    sequenceNumber: claimedSeq,
    year,
    nomorSurat: finalNomor,
    archiveFormat,
    hasArchivedPdf: Boolean(resolvedPdfB64 || existingById?.hasArchivedPdf),
    ...(resolvedPdfB64 ? {
      archivedPdfFileName: String(pdfMeta.fileName || cleanEntry.archivedPdfFileName || `${finalItemId}.pdf`).slice(0, 180),
      archivedPdfPageCount: Number(pdfMeta.pageCount || cleanEntry.archivedPdfPageCount) || 1,
      archivedPdfSizeBytes: Number(pdfMeta.sizeBytes || cleanEntry.archivedPdfSizeBytes) || 0
    } : {}),
    documentSnapshot: snapshot,
    ...(resolvedQrPlacement ? { qrPlacement: resolvedQrPlacement, qrPlacementUpdatedAt: nowIso } : {}),
    smartPagesSnapshot: shouldExternalizeSnap ? null : (resolvedSnapshot || cleanEntry.smartPagesSnapshot || null),
    hasExternalSnapshot: shouldExternalizeSnap,
    snapshotPageCount: resolvedSnapshot?.pages?.length || Number(cleanEntry.snapshotPageCount) || 0,
    isLocked: true,
    signerRole: requestedSignerRole || entry.signerRole || 'kepala_sekolah',
    verificationStatus: authorizeSah || combinedAlreadyAuthorized ? 'sah' : (requestAcc ? 'pending_acc' : (entry.verificationStatus || 'unverified')),
    accStatus: authorizeSah || combinedAlreadyAuthorized ? 'approved' : (requestAcc ? 'pending' : (entry.accStatus || '')),
    isVerifiedSah: Boolean(authorizeSah || combinedAlreadyAuthorized),
    ...((authorizeSah || combinedAlreadyAuthorized) && payload?.verificationId && !cleanEntry.verificationId
      ? {
          verificationId: payload.verificationId,
          verificationUrl: payload.verificationUrl || cleanEntry.verificationUrl || '',
          manageToken: payload.manageToken || cleanEntry.manageToken || '',
          verificationStatement: payload.verificationStatement || cleanEntry.verificationStatement || ''
        }
      : {}),
    isCombinedMailMerge,
    mergeCount: Number(entry.mergeCount) || 0,
    showKopEachPage: Boolean(entry.showKopEachPage),
    verificationMode: String(entry.verificationMode || ''),
    mailMergeVerifications: Array.isArray(entry.mailMergeVerifications) ? entry.mailMergeVerifications.slice(0, 600) : [],
    recordedBy: user.username,
    recordedByRole: user.role,
    requestedBy: requestAcc ? user.username : (entry.requestedBy || ''),
    requestedByName: requestAcc ? (user.displayName || user.username) : (entry.requestedByName || ''),
    requestedByRole: requestAcc ? user.role : (entry.requestedByRole || ''),
    requestedAt: requestAcc ? nowIso : (entry.requestedAt || null),
    requestNote: requestAcc ? requestNote : (entry.requestNote || ''),
    authorizedBy: authorizeSah ? user.username : (combinedAlreadyAuthorized ? (entry.authorizedBy || user.username) : ''),
    authorizedByRole: authorizeSah ? user.role : (combinedAlreadyAuthorized ? (entry.authorizedByRole || user.role) : ''),
    delegatedByKepsek: Boolean(authorizeSah ? roleCheck.delegated : entry.delegatedByKepsek),
    delegatedNote: roleCheck.delegated ? `Disahkan oleh TU (${user.displayName}) atas persetujuan delegasi Kepala Sekolah/Admin` : (entry.delegatedNote || ''),
    cloudSynced: (authorizeSah || combinedAlreadyAuthorized) ? (cloudSynced || Boolean(entry.cloudSynced)) : true,
    driveSynced: Boolean(existingById?.driveSynced),
    driveDocxFileId: existingById?.driveDocxFileId || '',
    driveDocxUrl: existingById?.driveDocxUrl || '',
    drivePdfFileId: existingById?.drivePdfFileId || '',
    drivePdfUrl: existingById?.drivePdfUrl || '',
    driveJsonFileId: existingById?.driveJsonFileId || '',
    driveJsonUrl: existingById?.driveJsonUrl || '',
    recordedAt: entry.recordedAt || nowIso
  };

  // Simpan arsip Surat Keluar ke Netlify Blobs & naikkan syncRev TERLEBIH DAHULU
  // sebelum memanggil Google Drive Bridge agar keterlambatan Apps Script tidak pernah membatalkan penyimpanan cloud!
  let nextList = sortOutgoingList([finalItem, ...existingList.filter(i => i.id !== finalItem.id)]);
  await setUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  let syncMeta = await bumpSyncMeta(
    wsStore,
    requestAcc ? 'acc_requested' : (authorizeSah ? 'outgoing_sah' : 'outgoing_recorded'),
    nextList,
    unitId
  );

  const gasItemPayload = shouldExternalizeSnap
    ? { ...finalItem, smartPagesSnapshot: null, documentSnapshot: null }
    : finalItem;
  const gasRes = await callGasBridge(wsStore, env, 'archive_outgoing', {
    unitId,
    schoolName: defaults.schoolProfile.schoolName,
    item: gasItemPayload,
    docxBase64: body.docxBase64 || '',
    pdfBase64: resolvedPdfB64 || '',
    actorUsername: user.username
  }, fetchImpl, { timeoutMs: 6000 });

  if (gasRes.ok && gasRes.data) {
    finalItem.driveSynced = true;
    finalItem.driveDocxFileId = gasRes.data.driveDocxFileId || '';
    finalItem.driveDocxUrl = gasRes.data.driveDocxUrl || '';
    finalItem.drivePdfFileId = gasRes.data.drivePdfFileId || '';
    finalItem.drivePdfUrl = gasRes.data.drivePdfUrl || '';
    finalItem.driveJsonFileId = gasRes.data.driveJsonFileId || '';
    finalItem.driveJsonUrl = gasRes.data.driveJsonUrl || '';
    nextList = sortOutgoingList([finalItem, ...existingList.filter(i => i.id !== finalItem.id)]);
    await setUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, nextList);
    syncMeta = await bumpSyncMeta(wsStore, 'outgoing_drive_synced', nextList, unitId);
  }

  return jsonResponse({
    ok: true,
    unitId,
    item: finalItem,
    verification: verificationRecord,
    syncRev: syncMeta.rev,
    driveSync: gasRes.ok ? { ok: true, url: finalItem.drivePdfUrl || finalItem.driveDocxUrl || finalItem.driveJsonUrl } : { ok: false, error: gasRes.error || '' }
  }, 201);
}

async function handleAuthorizeOutgoing(user, unitId, body, wsStore, verifyStore, env, fetchImpl) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const defaults = getUnitDefaultsSnapshot(unitId);
  const itemId = String(body.outgoingId || '').trim();
  const requestedRole = String(body.signerRole || 'kepala_sekolah').trim();

  const roleCheck = canUserUseSignerRole(user, permissions, requestedRole);
  if (!roleCheck.allowed) {
    return jsonResponse({ ok: false, error: roleCheck.reason }, 403);
  }

  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }

  const payload = body.verificationPayload ? { ...body.verificationPayload } : {};
  if (!payload.verificationId) {
    return jsonResponse({ ok: false, error: 'Payload verifikasi QR tidak valid.' }, 400);
  }
  const letterUnitId = resolveOutgoingLetterUnit({
    entry: target,
    payload,
    schoolProfile: body.schoolProfile,
    fallbackUnitId: targetUnitId
  });
  const storedSchool = await getUnitBlob(wsStore, targetUnitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' });
  const effectiveUnitSchool = await resolveEffectiveUnitSchool(wsStore, targetUnitId, letterUnitId, storedSchool, body.schoolProfile, defaults);

  payload.unitId = letterUnitId;
  if (!payload.schoolName) payload.schoolName = effectiveUnitSchool.schoolName;
  if (!payload.schoolNpsn && effectiveUnitSchool.npsn) payload.schoolNpsn = effectiveUnitSchool.npsn;
  if (!payload.principalName) payload.principalName = effectiveUnitSchool.principalName;
  if (!payload.signerSignatureImage && (payload.signerRole || requestedRole) !== 'tata_usaha') {
    payload.signerSignatureImage = sanitizeSignatureDataUrl(effectiveUnitSchool?.principalSignatureImage || '');
  }

  const pubRec = buildPublicVerificationRecord(payload, user, roleCheck.delegated);
  pubRec.unitId = letterUnitId;
  try {
    const hmacSecret = await resolveServerHmacSecret(wsStore, env);
    const seal = computeVerificationSeal(pubRec, hmacSecret);
    pubRec.docFingerprint = seal.docFingerprint;
    if (seal.signatureMac) pubRec.signatureMac = seal.signatureMac;
  } catch {}
  await verifyStore.setJSON(pubRec.verificationId, pubRec);

  const updatedItem = {
    ...target,
    unitId: letterUnitId,
    signerRole: payload.signerRole || requestedRole,
    signerTitle: payload.signerTitle || target.signerTitle,
    signerName: payload.signerName || target.signerName,
    signerNip: payload.signerNip ?? target.signerNip,
    verificationStatus: 'sah',
    accStatus: 'approved',
    isVerifiedSah: true,
    verificationId: payload.verificationId,
    verificationUrl: payload.verificationUrl || target.verificationUrl,
    qrDataUrl: body.qrDataUrl || target.qrDataUrl,
    manageToken: payload.manageToken || target.manageToken,
    verificationStatement: payload.verificationStatement || target.verificationStatement,
    verificationDetails: payload.details || target.verificationDetails,
    cloudSynced: true,
    authorizedBy: user.username,
    authorizedByRole: user.role,
    delegatedByKepsek: Boolean(roleCheck.delegated),
    authorizedAt: new Date().toISOString(),
    rejectedAt: null,
    rejectedReason: '',
    revokedAt: null,
    revokedReason: ''
  };

  const nextList = sortOutgoingList(existingList.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'outgoing_authorized', nextList, targetUnitId);

  const gasRes = await callGasBridge(wsStore, env, 'update_outgoing_status', {
    unitId: targetUnitId,
    schoolName: defaults.schoolProfile.schoolName,
    item: updatedItem,
    statusAction: 'SAH_QR',
    actorUsername: user.username,
    note: roleCheck.delegated ? 'Pengesahan delegasi TU' : 'Pengesahan resmi'
  }, fetchImpl);

  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    verification: stripVerificationSecrets(pubRec),
    syncRev: syncMeta.rev,
    driveSync: gasRes
  }, 200);
}

const LOCKED_NAMED_ENTITIES = {
  nbsp: ' ',
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  ndash: '–',
  mdash: '—',
  lsquo: '‘',
  rsquo: '’',
  ldquo: '“',
  rdquo: '”',
  bull: '•',
  hellip: '…',
  deg: '°',
  times: '×',
  divide: '÷',
  plusmn: '±',
  copy: '©',
  reg: '®',
  trade: '™'
};

function decodeLockedHtmlEntities(str = '') {
  return String(str || '').replace(/&(#x[0-9a-f]+|#\d+|[a-z][a-z0-9]*);/gi, (full, ent) => {
    const low = ent.toLowerCase();
    if (low.startsWith('#x')) {
      const cp = parseInt(low.slice(2), 16);
      return Number.isFinite(cp) && cp > 0 ? String.fromCodePoint(cp) : full;
    }
    if (low.startsWith('#')) {
      const cp = parseInt(low.slice(1), 10);
      return Number.isFinite(cp) && cp > 0 ? String.fromCodePoint(cp) : full;
    }
    return Object.prototype.hasOwnProperty.call(LOCKED_NAMED_ENTITIES, low) ? LOCKED_NAMED_ENTITIES[low] : full;
  });
}

function syncLockedNomorHtmlForCheck(html = '', nomorSurat = '') {
  const clean = String(nomorSurat || '').trim();
  if (!clean || !html) return String(html || '');
  const fullNomor = /^nomor\s*:/i.test(clean) ? clean : `Nomor: ${clean}`;
  return String(html).replace(
    /(<(?:p|div)[^>]*data-smart-role=["']nomor["'][^>]*>)([\s\S]*?)(<\/(?:p|div)>)/i,
    (_, openTag, _old, closeTag) => `${openTag}${fullNomor}${closeTag}`
  );
}

function normalizeLockedLetterPlainText(pages = []) {
  return decodeLockedHtmlEntities(
    (Array.isArray(pages) ? pages : [])
      .map(p => String(p?.html || ''))
      .join(' ')
      .replace(/<(script|style|iframe|object|applet|noscript|template|svg|math|xml|head|title|frameset|frame|portal)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, ' ')
      .replace(/<!--[\s\S]*?-->/g, ' ')
      .replace(/<[^>]+>/g, ' ')
  )
    .replace(/[\u200B-\u200D\uFEFF\u00AD]/g, '')
    .replace(/\s+/g, '')
    .trim();
}

async function handleUpdateOutgoingQr(user, unitId, body, wsStore) {
  const itemId = String(body.outgoingId || '').trim();
  const rawPlacement = body.qrPlacement && typeof body.qrPlacement === 'object' ? body.qrPlacement : null;
  if (!itemId || !rawPlacement) {
    return jsonResponse({ ok: false, error: 'Parameter outgoingId dan qrPlacement wajib diisi.' }, 400);
  }
  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }
  const nowIso = new Date().toISOString();
  const cleanPlacement = { ...rawPlacement };

  let nextSmartSnap = target.smartPagesSnapshot;
  let nextHasExternalSnap = Boolean(target.hasExternalSnapshot);
  const incomingSnap = body.smartPagesSnapshot && typeof body.smartPagesSnapshot === 'object'
    && Array.isArray(body.smartPagesSnapshot.pages)
    ? body.smartPagesSnapshot
    : null;

  if (incomingSnap) {
    let existingSnap = target.smartPagesSnapshot;
    if (target.hasExternalSnapshot) {
      const extSnap = await getUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${itemId}`, { type: 'json' });
      if (extSnap && Array.isArray(extSnap.pages) && extSnap.pages.length > 0) {
        existingSnap = extSnap;
      }
    }
    if (existingSnap && Array.isArray(existingSnap.pages) && existingSnap.pages.length > 0) {
      const oldPlain = normalizeLockedLetterPlainText(existingSnap.pages);
      const newPlain = normalizeLockedLetterPlainText(incomingSnap.pages);
      let oldPlainSynced = oldPlain;
      if (target.nomorSurat && !target.isCombinedMailMerge) {
        const syncedPages = existingSnap.pages.map((p, idx) => (
          idx === 0 ? { ...p, html: syncLockedNomorHtmlForCheck(p?.html || '', target.nomorSurat) } : p
        ));
        oldPlainSynced = normalizeLockedLetterPlainText(syncedPages);
      }
      if (oldPlain && newPlain !== oldPlain && newPlain !== oldPlainSynced) {
        return jsonResponse({
          ok: false,
          error: 'Isi teks surat keluar terkunci permanen — hanya posisi tata letak, spasi, dan Barcode QR yang boleh disesuaikan.'
        }, 403);
      }
    }
    const snapStr = JSON.stringify(incomingSnap);
    if (target.hasExternalSnapshot || snapStr.length > 80_000) {
      await setUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${itemId}`, incomingSnap);
      nextSmartSnap = null;
      nextHasExternalSnap = true;
    } else {
      nextSmartSnap = incomingSnap;
    }
  }

  const nextSnapDoc = target.documentSnapshot && typeof target.documentSnapshot === 'object'
    ? { ...target.documentSnapshot, qrPlacement: cleanPlacement }
    : target.documentSnapshot;
  const updatedItem = {
    ...target,
    qrPlacement: cleanPlacement,
    qrPlacementUpdatedAt: nowIso,
    hasExternalSnapshot: nextHasExternalSnap,
    smartPagesSnapshot: nextSmartSnap,
    ...(nextSnapDoc ? { documentSnapshot: nextSnapDoc } : {})
  };
  const nextList = sortOutgoingList(existingList.map(i => (i.id === target.id ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'outgoing_qr_updated', nextList, targetUnitId);
  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    syncRev: syncMeta.rev
  }, 200);
}

async function handleUpdateOutgoingFromEditor(user, unitId, body, wsStore, verifyStore, env, fetchImpl) {
  const itemId = String(body.outgoingId || body.entry?.id || '').trim();
  const entry = body.entry && typeof body.entry === 'object' ? body.entry : {};
  if (!itemId) {
    return jsonResponse({ ok: false, error: 'Parameter outgoingId wajib diisi.' }, 400);
  }
  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }

  const resolvedPermissions = targetUnitId === unitId ? await getEffectivePermissions(wsStore, unitId) : await getEffectivePermissions(wsStore, targetUnitId);
  const requestedRole = String(body.signerRole || entry.signerRole || target.signerRole || 'kepala_sekolah').trim();
  const roleCheck = canUserUseSignerRole(user, resolvedPermissions, requestedRole);
  const canEditOwnDraft = user.role === 'admin' || user.username === target.recordedBy || user.username === target.authorizedBy;
  if (target.isVerifiedSah && !roleCheck.allowed && !canEditOwnDraft) {
    return jsonResponse({ ok: false, error: roleCheck.reason || 'Anda tidak memiliki izin memperbarui arsip Surat Keluar ini.' }, 403);
  }

  const defaults = getUnitDefaultsSnapshot(targetUnitId);
  const nowIso = new Date().toISOString();
  const cleanEntry = { ...entry };
  const resolvedDocSnap = cleanEntry.documentSnapshot || cleanEntry.document || target.documentSnapshot || null;
  delete cleanEntry.document;
  const resolvedQrPlacement = (cleanEntry.qrPlacement && typeof cleanEntry.qrPlacement === 'object')
    ? cleanEntry.qrPlacement
    : (resolvedDocSnap?.qrPlacement && typeof resolvedDocSnap.qrPlacement === 'object' ? resolvedDocSnap.qrPlacement : target.qrPlacement || null);

  let resolvedSnapshot = null;
  try {
    resolvedSnapshot = await decodeOutgoingSmartSnapshotFromEntry(targetUnitId, entry, wsStore);
  } catch (snapErr) {
    return jsonResponse({ ok: false, error: `Gagal memproses lampiran halaman surat: ${snapErr?.message || 'corrupt snapshot'}` }, 400);
  }

  let resolvedPdfB64 = '';
  try {
    resolvedPdfB64 = await resolveIncomingBase64FromBodyOrChunks(targetUnitId, {
      fileBase64: body.pdfBase64,
      uploadId: body.pdfUploadId,
      totalChunks: body.pdfTotalChunks
    }, wsStore);
  } catch (pdfErr) {
    return jsonResponse({ ok: false, error: `Gagal memproses arsip PDF: ${pdfErr?.message || 'corrupt pdf'}` }, 400);
  }

  let nextSmartSnap = target.smartPagesSnapshot || null;
  let nextHasExternalSnap = Boolean(target.hasExternalSnapshot);
  if (resolvedSnapshot) {
    const snapSize = JSON.stringify(resolvedSnapshot).length;
    if (nextHasExternalSnap || snapSize > 80_000) {
      await setUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${target.id}`, resolvedSnapshot);
      nextSmartSnap = null;
      nextHasExternalSnap = true;
    } else {
      nextSmartSnap = resolvedSnapshot;
    }
  }

  const pdfMeta = body.archivedPdfMeta && typeof body.archivedPdfMeta === 'object' ? body.archivedPdfMeta : {};
  if (resolvedPdfB64) {
    await setUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_PDF_PREFIX}${target.id}`, {
      pdfBase64: resolvedPdfB64,
      fileName: String(pdfMeta.fileName || target.archivedPdfFileName || `${target.id}.pdf`).slice(0, 180),
      pageCount: Number(pdfMeta.pageCount || target.archivedPdfPageCount) || 1,
      sizeBytes: Number(pdfMeta.sizeBytes || target.archivedPdfSizeBytes) || 0,
      updatedAt: nowIso
    });
  }

  const nextNomor = String(cleanEntry.nomorSurat || target.nomorSurat || '').trim() || target.nomorSurat;
  const nextTitle = String(cleanEntry.title || target.title || '').trim() || target.title;
  const nextPerihal = String(cleanEntry.perihal || target.perihal || nextTitle).trim();
  const nextRecipient = String(cleanEntry.recipientName || target.recipientName || '').trim() || target.recipientName;
  const nextTanggal = String(cleanEntry.tanggalSurat || target.tanggalSurat || '').trim() || target.tanggalSurat;
  const nextTypeCode = String(cleanEntry.typeCode || target.typeCode || '').trim().toUpperCase() || target.typeCode;

  const updatedItem = {
    ...target,
    title: nextTitle,
    perihal: nextPerihal,
    recipientName: nextRecipient,
    tanggalSurat: nextTanggal,
    nomorSurat: nextNomor,
    typeCode: nextTypeCode,
    signerName: cleanEntry.signerName || target.signerName,
    summary: cleanEntry.summary ?? target.summary,
    archiveFormat: (body.archiveFormat === 'pdf' || resolvedPdfB64) ? 'pdf' : (target.archiveFormat || 'docx'),
    hasArchivedPdf: Boolean(resolvedPdfB64 || target.hasArchivedPdf),
    ...(resolvedPdfB64 ? {
      archivedPdfFileName: String(pdfMeta.fileName || target.archivedPdfFileName || `${target.id}.pdf`).slice(0, 180),
      archivedPdfPageCount: Number(pdfMeta.pageCount || target.archivedPdfPageCount) || 1,
      archivedPdfSizeBytes: Number(pdfMeta.sizeBytes || target.archivedPdfSizeBytes) || 0
    } : {}),
    documentSnapshot: resolvedDocSnap && resolvedQrPlacement
      ? { ...resolvedDocSnap, qrPlacement: resolvedQrPlacement }
      : resolvedDocSnap,
    ...(resolvedQrPlacement ? { qrPlacement: resolvedQrPlacement, qrPlacementUpdatedAt: nowIso } : {}),
    hasExternalSnapshot: nextHasExternalSnap,
    smartPagesSnapshot: nextSmartSnap,
    snapshotPageCount: resolvedSnapshot?.pages?.length || Number(target.snapshotPageCount) || 1,
    updatedFromEditorAt: nowIso,
    updatedFromEditorBy: user.username
  };

  const nextList = sortOutgoingList(existingList.map(i => (i.id === target.id ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  let syncMeta = await bumpSyncMeta(wsStore, 'outgoing_editor_updated', nextList, targetUnitId);

  if (target.verificationId && verifyStore) {
    try {
      const verRec = await verifyStore.get(target.verificationId, { type: 'json' });
      if (verRec) {
        const nextVerRec = {
          ...verRec,
          title: nextTitle,
          perihal: nextPerihal,
          recipientName: nextRecipient,
          tanggalSurat: nextTanggal,
          nomorSurat: nextNomor,
          typeCode: nextTypeCode,
          updatedAt: nowIso
        };
        if (Array.isArray(nextVerRec.details)) {
          nextVerRec.details = nextVerRec.details.map(d => {
            if (d?.label === 'Nomor Surat Resmi') return { ...d, value: nextNomor };
            if (d?.label === 'Atas Nama / Penerima') return { ...d, value: nextRecipient };
            if (d?.label === 'Tanggal Surat') return { ...d, value: nextTanggal };
            if (d?.label === 'Perihal / Keperluan') return { ...d, value: nextPerihal };
            return d;
          });
        }
        try {
          const hmacSecret = await resolveServerHmacSecret(wsStore, env);
          const seal = computeVerificationSeal(nextVerRec, hmacSecret);
          nextVerRec.docFingerprint = seal.docFingerprint;
          if (seal.signatureMac) nextVerRec.signatureMac = seal.signatureMac;
        } catch {}
        await verifyStore.setJSON(target.verificationId, nextVerRec);
      }
    } catch {}
  }

  let gasRes = { ok: false, error: '' };
  if (body.docxBase64 || resolvedPdfB64) {
    const gasItemPayload = nextHasExternalSnap
      ? { ...updatedItem, smartPagesSnapshot: null, documentSnapshot: null }
      : updatedItem;
    gasRes = await callGasBridge(wsStore, env, 'archive_outgoing', {
      unitId: targetUnitId,
      schoolName: defaults.schoolProfile.schoolName,
      item: gasItemPayload,
      docxBase64: body.docxBase64 || '',
      pdfBase64: resolvedPdfB64 || '',
      actorUsername: user.username
    }, fetchImpl, { timeoutMs: 5000 });
    if (gasRes.ok && gasRes.data) {
      updatedItem.driveSynced = true;
      updatedItem.driveDocxFileId = gasRes.data.driveDocxFileId || updatedItem.driveDocxFileId || '';
      updatedItem.driveDocxUrl = gasRes.data.driveDocxUrl || updatedItem.driveDocxUrl || '';
      updatedItem.drivePdfFileId = gasRes.data.drivePdfFileId || updatedItem.drivePdfFileId || '';
      updatedItem.drivePdfUrl = gasRes.data.drivePdfUrl || updatedItem.drivePdfUrl || '';
      updatedItem.driveJsonFileId = gasRes.data.driveJsonFileId || updatedItem.driveJsonFileId || '';
      updatedItem.driveJsonUrl = gasRes.data.driveJsonUrl || updatedItem.driveJsonUrl || '';
      const syncedList = sortOutgoingList(nextList.map(i => (i.id === target.id ? updatedItem : i)));
      await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, syncedList);
      syncMeta = await bumpSyncMeta(wsStore, 'outgoing_drive_synced', syncedList, targetUnitId);
    }
  }

  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    syncRev: syncMeta.rev,
    driveSync: gasRes
  }, 200);
}

async function handleReplaceOutgoingQr(user, unitId, body, wsStore, verifyStore, env, fetchImpl) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const defaults = getUnitDefaultsSnapshot(unitId);
  const itemId = String(body.outgoingId || '').trim();
  const payload = body.verificationPayload ? { ...body.verificationPayload } : null;
  if (!itemId || !payload?.verificationId) {
    return jsonResponse({ ok: false, error: 'Parameter outgoingId dan verificationPayload wajib diisi.' }, 400);
  }

  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }

  const resolvedPermissions = targetUnitId === unitId ? permissions : await getEffectivePermissions(wsStore, targetUnitId);
  const requestedRole = String(body.signerRole || payload.signerRole || target.signerRole || 'kepala_sekolah').trim();
  const roleCheck = canUserUseSignerRole(user, resolvedPermissions, requestedRole);
  if (!roleCheck.allowed) {
    return jsonResponse({ ok: false, error: roleCheck.reason }, 403);
  }

  const nowIso = new Date().toISOString();
  const oldVerId = target.verificationId || String(body.oldVerificationId || '').trim();
  if (oldVerId && oldVerId !== payload.verificationId) {
    try {
      const oldRec = await verifyStore.get(oldVerId, { type: 'json' });
      if (oldRec) {
        await verifyStore.setJSON(oldVerId, {
          ...oldRec,
          status: 'revoked',
          updatedAt: nowIso,
          revokedAt: nowIso,
          revokedBy: user.username,
          revokedReason: 'Barcode QR diganti dengan versi baru oleh pembuat/pejabat.'
        });
      }
    } catch {}
  }

  const storedSchool = await getUnitBlob(wsStore, targetUnitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' });
  const letterUnitId = target.unitId || targetUnitId;
  const effectiveUnitSchool = await resolveEffectiveUnitSchool(wsStore, targetUnitId, letterUnitId, storedSchool, body.schoolProfile, defaults);

  payload.unitId = letterUnitId;
  payload.sequenceNumber = target.sequenceNumber || payload.sequenceNumber;
  payload.nomorSurat = body.nomorSurat || target.nomorSurat || payload.nomorSurat;
  if (!payload.schoolName) payload.schoolName = effectiveUnitSchool.schoolName;
  if (!payload.schoolNpsn && effectiveUnitSchool.npsn) payload.schoolNpsn = effectiveUnitSchool.npsn;
  if (!payload.principalName) payload.principalName = effectiveUnitSchool.principalName;
  if (!payload.signerSignatureImage && requestedRole !== 'tata_usaha') {
    payload.signerSignatureImage = sanitizeSignatureDataUrl(effectiveUnitSchool?.principalSignatureImage || '');
  }

  const pubRec = buildPublicVerificationRecord(payload, user, roleCheck.delegated);
  pubRec.unitId = letterUnitId;
  try {
    const hmacSecret = await resolveServerHmacSecret(wsStore, env);
    const seal = computeVerificationSeal(pubRec, hmacSecret);
    pubRec.docFingerprint = seal.docFingerprint;
    if (seal.signatureMac) pubRec.signatureMac = seal.signatureMac;
  } catch {}
  await verifyStore.setJSON(pubRec.verificationId, pubRec);

  const nextPlacement = (body.qrPlacement && typeof body.qrPlacement === 'object')
    ? { ...body.qrPlacement }
    : (target.qrPlacement || null);
  const nextDocSnap = (body.documentSnapshot && typeof body.documentSnapshot === 'object')
    ? { ...body.documentSnapshot, ...(nextPlacement ? { qrPlacement: nextPlacement } : {}) }
    : (target.documentSnapshot ? { ...target.documentSnapshot, ...(nextPlacement ? { qrPlacement: nextPlacement } : {}) } : null);

  let nextSmartSnap = target.smartPagesSnapshot || null;
  if (body.smartPagesSnapshot && typeof body.smartPagesSnapshot === 'object') {
    const snapStr = JSON.stringify(body.smartPagesSnapshot);
    if (target.hasExternalSnapshot || snapStr.length > 80_000) {
      await setUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${itemId}`, body.smartPagesSnapshot);
      nextSmartSnap = null;
    } else {
      nextSmartSnap = body.smartPagesSnapshot;
    }
  }

  const updatedItem = {
    ...target,
    ...(body.title ? { title: String(body.title).trim() } : {}),
    ...(body.perihal ? { perihal: String(body.perihal).trim() } : {}),
    ...(body.recipientName ? { recipientName: String(body.recipientName).trim() } : {}),
    ...(body.tanggalSurat ? { tanggalSurat: String(body.tanggalSurat).trim() } : {}),
    ...(body.nomorSurat ? { nomorSurat: String(body.nomorSurat).trim() } : {}),
    signerRole: requestedRole,
    signerTitle: payload.signerTitle || target.signerTitle,
    signerName: payload.signerName || target.signerName,
    signerNip: payload.signerNip ?? target.signerNip,
    verificationStatus: 'sah',
    accStatus: 'approved',
    isVerifiedSah: true,
    verificationId: payload.verificationId,
    verificationUrl: payload.verificationUrl || target.verificationUrl,
    qrDataUrl: body.qrDataUrl || target.qrDataUrl,
    manageToken: payload.manageToken || target.manageToken,
    verificationStatement: payload.verificationStatement || target.verificationStatement,
    verificationDetails: payload.details || target.verificationDetails,
    ...(nextPlacement ? { qrPlacement: nextPlacement, qrPlacementUpdatedAt: nowIso } : {}),
    ...(nextDocSnap ? { documentSnapshot: nextDocSnap } : {}),
    smartPagesSnapshot: nextSmartSnap,
    qrReplacedAt: nowIso,
    cloudSynced: true
  };

  const nextList = sortOutgoingList(existingList.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'outgoing_qr_replaced', nextList, targetUnitId);

  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    verification: stripVerificationSecrets(pubRec),
    syncRev: syncMeta.rev
  }, 200);
}

async function handleSaveOutgoingPdf(user, unitId, body, wsStore, env, fetchImpl) {
  const itemId = String(body.outgoingId || '').trim();
  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const resolvedPermissions = targetUnitId === unitId ? permissions : await getEffectivePermissions(wsStore, targetUnitId);
  const roleAllowed = user.role === 'admin'
    || user.role === 'kepsek'
    || canUserRevokeLetter(user, resolvedPermissions, target)
    || target.recordedBy === user.username;
  if (!roleAllowed) {
    return jsonResponse({ ok: false, error: 'Anda tidak memiliki izin memperbarui arsip PDF surat ini.' }, 403);
  }

  let resolvedPdfB64 = '';
  try {
    try {
      resolvedPdfB64 = await resolveIncomingBase64FromBodyOrChunks(unitId, {
        fileBase64: body.pdfBase64,
        uploadId: body.pdfUploadId,
        totalChunks: body.pdfTotalChunks
      }, wsStore);
    } catch (firstErr) {
      if (targetUnitId !== unitId && body.pdfUploadId) {
        resolvedPdfB64 = await resolveIncomingBase64FromBodyOrChunks(targetUnitId, {
          fileBase64: body.pdfBase64,
          uploadId: body.pdfUploadId,
          totalChunks: body.pdfTotalChunks
        }, wsStore);
      } else {
        throw firstErr;
      }
    }
  } catch (pdfErr) {
    return jsonResponse({ ok: false, error: `Gagal memproses arsip PDF: ${pdfErr?.message || 'corrupt pdf'}` }, 400);
  }
  if (!resolvedPdfB64) {
    return jsonResponse({ ok: false, error: 'Data PDF kosong.' }, 400);
  }

  const nowIso = new Date().toISOString();
  const pdfMeta = body.archivedPdfMeta && typeof body.archivedPdfMeta === 'object' ? body.archivedPdfMeta : {};
  const fileName = String(pdfMeta.fileName || target.archivedPdfFileName || `${itemId}.pdf`).slice(0, 180);
  const pageCount = Number(pdfMeta.pageCount || target.archivedPdfPageCount) || 1;
  const sizeBytes = Number(pdfMeta.sizeBytes || target.archivedPdfSizeBytes) || 0;

  await setUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_PDF_PREFIX}${itemId}`, {
    pdfBase64: resolvedPdfB64,
    fileName,
    pageCount,
    sizeBytes,
    updatedAt: nowIso
  });

  const updatedItem = {
    ...target,
    archiveFormat: 'pdf',
    hasArchivedPdf: true,
    archivedPdfFileName: fileName,
    archivedPdfPageCount: pageCount,
    archivedPdfSizeBytes: sizeBytes,
    updatedAt: nowIso
  };
  let nextList = sortOutgoingList(existingList.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'outgoing_pdf_saved', nextList, targetUnitId);

  const defaults = getUnitDefaultsSnapshot(targetUnitId);
  const gasRes = await callGasBridge(wsStore, env, 'archive_outgoing', {
    unitId: targetUnitId,
    schoolName: defaults.schoolProfile.schoolName,
    item: { ...updatedItem, smartPagesSnapshot: null, documentSnapshot: null },
    pdfBase64: resolvedPdfB64,
    actorUsername: user.username
  }, fetchImpl, { timeoutMs: 6000 });
  if (gasRes.ok && gasRes.data?.drivePdfFileId) {
    updatedItem.driveSynced = true;
    updatedItem.drivePdfFileId = gasRes.data.drivePdfFileId;
    updatedItem.drivePdfUrl = gasRes.data.drivePdfUrl || updatedItem.drivePdfUrl || '';
    nextList = sortOutgoingList(existingList.map(i => (i.id === itemId ? updatedItem : i)));
    await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  }

  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    syncRev: syncMeta.rev
  }, 200);
}

async function handleRevokeOutgoing(user, unitId, body, wsStore, verifyStore, env, fetchImpl) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const defaults = getUnitDefaultsSnapshot(unitId);
  const itemId = String(body.outgoingId || '').trim();
  const nextStatus = body.status === 'sah' ? 'sah' : 'revoked';
  const reason = String(body.reason || '').trim();

  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }

  const resolvedPermissions = targetUnitId === unitId ? permissions : await getEffectivePermissions(wsStore, targetUnitId);
  if (!canUserRevokeLetter(user, resolvedPermissions, target)) {
    return jsonResponse({ ok: false, error: 'Anda tidak memiliki izin mencabut / mengubah status pengesahan surat ini.' }, 403);
  }

  const verificationIdsToUpdate = Array.from(new Set([
    ...(target.verificationId ? [target.verificationId] : []),
    ...(Array.isArray(target.mailMergeVerifications) ? target.mailMergeVerifications.map(v => v?.verificationId).filter(Boolean) : [])
  ]));
  if (verificationIdsToUpdate.length > 0) {
    const nowIso = new Date().toISOString();
    await Promise.all(verificationIdsToUpdate.map(async (vId) => {
      try {
        const verExisting = await verifyStore.get(vId, { type: 'json' });
        if (verExisting) {
          await verifyStore.setJSON(vId, {
            ...verExisting,
            status: nextStatus,
            updatedAt: nowIso,
            revokedAt: nextStatus === 'revoked' ? nowIso : null,
            revokedReason: nextStatus === 'revoked' ? (reason || 'Dicabut oleh pejabat berwenang.') : '',
            updatedByUser: user.username
          });
        }
      } catch {}
    }));
  }

  const nowIso = new Date().toISOString();
  const updatedItem = {
    ...target,
    verificationStatus: nextStatus,
    isVerifiedSah: nextStatus === 'sah',
    revokedAt: nextStatus === 'revoked' ? nowIso : null,
    revokedReason: nextStatus === 'revoked' ? (reason || 'Dicabut oleh pejabat berwenang.') : '',
    cloudSynced: true
  };

  const nextList = sortOutgoingList(existingList.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, nextStatus === 'revoked' ? 'outgoing_revoked' : 'outgoing_restored', nextList, targetUnitId);

  await callGasBridge(wsStore, env, 'update_outgoing_status', {
    unitId: targetUnitId,
    schoolName: defaults.schoolProfile.schoolName,
    item: { ...updatedItem, smartPagesSnapshot: null },
    statusAction: nextStatus === 'revoked' ? 'CABUT_SAH' : 'SAHKAN_ULANG',
    actorUsername: user.username,
    note: updatedItem.revokedReason
  }, fetchImpl, { timeoutMs: 6000 });

  return jsonResponse({ ok: true, unitId: targetUnitId, item: updatedItem, syncRev: syncMeta.rev }, 200);
}

async function deleteVerificationIdsFromStore(verifyStore, verificationIds = []) {
  if (!verifyStore || !Array.isArray(verificationIds) || verificationIds.length === 0) return [];
  const deletedIds = [];
  const nowIso = new Date().toISOString();
  await Promise.all(verificationIds.map(async (vId) => {
    const cleanId = String(vId || '').trim();
    if (!cleanId) return;
    try {
      if (typeof verifyStore.delete === 'function') {
        await verifyStore.delete(cleanId);
        deletedIds.push(cleanId);
      } else {
        const existingVer = await verifyStore.get(cleanId, { type: 'json' });
        if (existingVer) {
          await verifyStore.setJSON(cleanId, { ...existingVer, status: 'revoked', deletedAt: nowIso });
          deletedIds.push(cleanId);
        }
      }
    } catch {}
  }));
  return deletedIds;
}

async function handleDeleteOutgoing(user, unitId, body, wsStore, verifyStore = null) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const itemId = String(body.outgoingId || '').trim();
  const reqVerId = String(body.verificationId || '').trim();
  const fromQrDelete = Boolean(body.fromQrDelete);
  const { target, targetUnitId, list: existingList } = itemId
    ? await findOutgoingItemWithUnit(wsStore, user, unitId, itemId)
    : { target: null, targetUnitId: unitId, list: [] };

  if (!target) {
    // Jika catatan Surat Keluar tidak ditemukan namun ada verificationId dari hapus barcode kanvas, bersihkan verifyStore bila berhak
    if (fromQrDelete && reqVerId && verifyStore) {
      const verRec = await verifyStore.get(reqVerId, { type: 'json' });
      const canCleanOrphan = user.role === 'admin'
        || user.role === 'kepsek'
        || (user.role === 'tu' && (permissions.allowTuDeleteOutgoing === true || canUserRevokeLetter(user, permissions, verRec || {})));
      if (!canCleanOrphan) {
        return jsonResponse({ ok: false, error: 'Anda tidak memiliki izin menghapus data pengesahan QR ini.' }, 403);
      }
      const deletedVerificationIds = await deleteVerificationIdsFromStore(verifyStore, [reqVerId]);
      return jsonResponse({ ok: true, unitId, deletedVerificationIds, orphanCleaned: true }, 200);
    }
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }

  const resolvedPermissions = targetUnitId === unitId ? permissions : await getEffectivePermissions(wsStore, targetUnitId);
  const canDel = user.role === 'admin'
    || user.role === 'kepsek'
    || (user.role === 'tu' && resolvedPermissions.allowTuDeleteOutgoing === true)
    || (fromQrDelete && canUserRevokeLetter(user, resolvedPermissions, target));
  if (!canDel) {
    return jsonResponse({ ok: false, error: 'Hanya Admin atau Kepala Sekolah yang dapat menghapus catatan Surat Keluar terkunci.' }, 403);
  }

  const nextList = existingList.filter(i => i.id !== itemId);
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  try { await deleteUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${itemId}`); } catch {}
  try { await deleteUnitBlob(wsStore, targetUnitId, `${BLOB_KEYS.OUTGOING_PDF_PREFIX}${itemId}`); } catch {}

  const verificationIdsToDelete = Array.from(new Set([
    ...(target.verificationId ? [target.verificationId] : []),
    ...(reqVerId ? [reqVerId] : []),
    ...(Array.isArray(target.mailMergeVerifications) ? target.mailMergeVerifications.map(v => v?.verificationId).filter(Boolean) : [])
  ]));
  const deletedVerificationIds = await deleteVerificationIdsFromStore(verifyStore, verificationIdsToDelete);

  const deletedSeq = Number(target.sequenceNumber) || 0;
  const deletedYear = String(target.year || new Date().getFullYear());
  const stillUsedSeq = nextList.some(i =>
    String(i.year || '') === deletedYear && Number(i.sequenceNumber || 0) === deletedSeq
  );
  if (deletedSeq > 0 && !stillUsedSeq) {
    try {
      await deleteUnitBlob(wsStore, targetUnitId, `seq_claim_${deletedYear}_${String(deletedSeq).padStart(4, '0')}`);
    } catch {}
  }

  const syncMeta = await bumpSyncMeta(wsStore, 'outgoing_deleted', nextList, targetUnitId);
  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    remaining: nextList.length,
    deletedVerificationIds,
    releasedSequenceNumber: (!stillUsedSeq && deletedSeq > 0) ? deletedSeq : null,
    syncRev: syncMeta.rev
  }, 200);
}

async function handleUpdatePermissions(user, unitId, body, wsStore) {
  if (user.role !== 'admin' && user.role !== 'kepsek') {
    return jsonResponse({ ok: false, error: 'Hanya Kepala Sekolah atau Administrator yang dapat mengatur persetujuan hak akses.' }, 403);
  }

  const current = await getEffectivePermissions(wsStore, unitId);
  const patch = body.permissions || {};

  const next = {
    ...current,
    unitId,
    allowTuSignPrincipal: patch.allowTuSignPrincipal !== undefined ? Boolean(patch.allowTuSignPrincipal) : current.allowTuSignPrincipal,
    allowTuSignKepsekDanTu: patch.allowTuSignKepsekDanTu !== undefined ? Boolean(patch.allowTuSignKepsekDanTu) : current.allowTuSignKepsekDanTu,
    note: patch.note !== undefined ? String(patch.note).slice(0, 240) : current.note,
    updatedAt: new Date().toISOString(),
    updatedBy: user.username,
    updatedByRole: user.role
  };

  if (user.role === 'admin') {
    if (patch.allowTuRevokePrincipalQr !== undefined) next.allowTuRevokePrincipalQr = Boolean(patch.allowTuRevokePrincipalQr);
    if (patch.allowTuManageApiVault !== undefined) next.allowTuManageApiVault = Boolean(patch.allowTuManageApiVault);
    if (patch.allowTuDeleteOutgoing !== undefined) next.allowTuDeleteOutgoing = Boolean(patch.allowTuDeleteOutgoing);
    if (patch.allowTuDeleteIncoming !== undefined) next.allowTuDeleteIncoming = Boolean(patch.allowTuDeleteIncoming);
  }

  await setUnitBlob(wsStore, unitId, BLOB_KEYS.PERMISSIONS, next);
  const syncMeta = await bumpSyncMeta(wsStore, 'permissions_updated', null, unitId);
  return jsonResponse({ ok: true, unitId, permissions: next, syncRev: syncMeta.rev }, 200);
}

async function handleManageUsers(user, body, wsStore, env) {
  if (user.role !== 'admin') {
    return jsonResponse({ ok: false, error: 'Hanya Administrator yang memiliki hak penuh mengelola akun pengguna.' }, 403);
  }

  const users = await ensureInitialUsers(wsStore, env);
  const op = String(body.op || '').trim();
  const nowIso = new Date().toISOString();

  if (op === 'list') {
    return jsonResponse({ ok: true, users: users.map(sanitizePublicUser) }, 200);
  }

  if (op === 'create') {
    const username = String(body.username || '').trim().toLowerCase().replace(/[^a-z0-9._@-]/g, '');
    const displayName = String(body.displayName || '').trim();
    const role = ['admin', 'kepsek', 'tu', 'walas'].includes(body.role) ? body.role : 'tu';
    const assignedUnitId = normalizeUserUnitScope(body.assignedUnitId ?? body.userUnitId ?? body.unitId, role);
    const assignedClass = String(body.assignedClass || '').trim().slice(0, 60);
    const defaultUnit = assignedUnitId === 'smp' ? 'smp' : 'smk';
    const password = String(body.password || '');

    if (!username || username.length < 3 || password.length < 6) {
      return jsonResponse({ ok: false, error: 'Username minimal 3 huruf & password/PIN minimal 6 karakter.' }, 400);
    }
    if (users.some(u => String(u.username || '').toLowerCase() === username)) {
      return jsonResponse({ ok: false, error: `Username "${username}" sudah digunakan.` }, 409);
    }

    const { salt, hash } = hashPasswordWithSalt(password);
    const created = {
      id: `usr_${Date.now()}_${crypto.randomBytes(2).toString('hex')}`,
      username,
      displayName: displayName || username,
      role,
      unitId: assignedUnitId,
      defaultUnit,
      assignedClass,
      active: true,
      isDefaultAccount: false,
      authSource: 'local',
      passwordSalt: salt,
      passwordHash: hash,
      createdAt: nowIso,
      updatedAt: nowIso,
      createdBy: user.username
    };
    const nextUsers = [...users, created];
    await wsStore.setJSON(BLOB_KEYS.USERS, nextUsers);
    return jsonResponse({ ok: true, user: sanitizePublicUser(created), users: nextUsers.map(sanitizePublicUser) }, 201);
  }

  const targetId = String(body.targetUserId || '').trim();
  const idx = users.findIndex(u => u.id === targetId);
  if (idx < 0) {
    return jsonResponse({ ok: false, error: 'Akun pengguna tidak ditemukan.' }, 404);
  }
  const target = users[idx];

  if (op === 'update') {
    const nextRole = ['admin', 'kepsek', 'tu', 'walas'].includes(body.role) ? body.role : target.role;
    const rawUnitOverride = body.assignedUnitId ?? body.userUnitId;
    const nextUnitScope = rawUnitOverride !== undefined
      ? normalizeUserUnitScope(rawUnitOverride, nextRole)
      : normalizeUserUnitScope(target.unitId, nextRole);
    const nextDefaultUnit = nextUnitScope === 'smp' ? 'smp' : (nextUnitScope === 'smk' ? 'smk' : (target.defaultUnit || 'smk'));
    const nextAssignedClass = body.assignedClass !== undefined
      ? String(body.assignedClass || '').trim().slice(0, 60)
      : String(target.assignedClass || '').trim();
    const nextActive = body.active !== undefined ? Boolean(body.active) : (target.active !== false);

    // Super Admin utama ('admin' / usr_admin_1) tidak dapat dinonaktifkan atau diturunkan perannya oleh siapa pun
    if (isSuperAdminUser(target) && (nextRole !== 'admin' || !nextActive)) {
      return jsonResponse({
        ok: false,
        error: 'Akun Super Administrator utama (pemegang kendali penuh) tidak dapat dinonaktifkan atau diturunkan perannya.'
      }, 403);
    }
    if (isSuperAdminUser(target) && !isSuperAdminUser(user)) {
      return jsonResponse({
        ok: false,
        error: 'Hanya Super Administrator utama sendiri yang dapat mengubah password akun Super Admin.'
      }, 403);
    }

    // Pastikan selalu ada minimal 1 Admin aktif
    if (target.role === 'admin' && (nextRole !== 'admin' || !nextActive)) {
      const remainingAdmins = users.filter(u => u.id !== target.id && u.role === 'admin' && u.active !== false);
      if (remainingAdmins.length === 0) {
        return jsonResponse({ ok: false, error: 'Minimal harus ada 1 akun Administrator yang aktif.' }, 400);
      }
    }

    const adminCustomizedRole = (body.role !== undefined || rawUnitOverride !== undefined || body.displayName !== undefined)
      ? true
      : Boolean(target.roleCustomizedByAdmin);

    users[idx] = {
      ...target,
      displayName: body.displayName !== undefined ? String(body.displayName).trim() : target.displayName,
      role: nextRole,
      unitId: nextUnitScope,
      defaultUnit: nextDefaultUnit,
      assignedClass: nextAssignedClass,
      active: nextActive,
      roleCustomizedByAdmin: adminCustomizedRole,
      updatedAt: nowIso
    };
    if (body.newPassword && String(body.newPassword).length >= 6) {
      const { salt, hash } = hashPasswordWithSalt(String(body.newPassword));
      users[idx].passwordSalt = salt;
      users[idx].passwordHash = hash;
      users[idx].isDefaultAccount = false;
    }

    await wsStore.setJSON(BLOB_KEYS.USERS, users);
    return jsonResponse({ ok: true, user: sanitizePublicUser(users[idx]), users: users.map(sanitizePublicUser) }, 200);
  }

  if (op === 'delete') {
    if (isSuperAdminUser(target)) {
      return jsonResponse({ ok: false, error: 'Akun Super Administrator utama (bawaan sistem) tidak dapat dihapus.' }, 403);
    }
    if (isProtectedBuiltInAccount(target)) {
      return jsonResponse({
        ok: false,
        error: `Akun bawaan sistem "${target.username}" dijaga tetap ada. Gunakan tombol Nonaktifkan jika ingin mengunci aksesnya sementara.`
      }, 403);
    }
    if (target.id === user.id) {
      return jsonResponse({ ok: false, error: 'Anda tidak dapat menghapus akun yang sedang dipakai login.' }, 400);
    }
    if (target.role === 'admin') {
      const otherAdmins = users.filter(u => u.id !== target.id && u.role === 'admin' && u.active !== false);
      if (otherAdmins.length === 0) {
        return jsonResponse({ ok: false, error: 'Tidak bisa menghapus satu-satunya akun Administrator.' }, 400);
      }
    }
    const nextUsers = users.filter(u => u.id !== targetId);
    await wsStore.setJSON(BLOB_KEYS.USERS, nextUsers);
    return jsonResponse({ ok: true, users: nextUsers.map(sanitizePublicUser) }, 200);
  }

  return jsonResponse({ ok: false, error: `Operasi akun tidak dikenali: ${op}` }, 400);
}

async function handleChangeOwnPassword(user, body, wsStore, env) {
  const oldPassword = String(body.oldPassword || '');
  const newPassword = String(body.newPassword || '');
  if (!oldPassword || newPassword.length < 6) {
    return jsonResponse({ ok: false, error: 'Password lama wajib diisi dan password baru minimal 6 karakter.' }, 400);
  }
  const users = await ensureInitialUsers(wsStore, env);
  const idx = users.findIndex(u => u.id === user.id);
  if (idx < 0 || !verifyPasswordHash(oldPassword, users[idx].passwordSalt, users[idx].passwordHash)) {
    return jsonResponse({ ok: false, error: 'Password lama tidak sesuai.' }, 403);
  }
  const { salt, hash } = hashPasswordWithSalt(newPassword);
  users[idx] = {
    ...users[idx],
    passwordSalt: salt,
    passwordHash: hash,
    isDefaultAccount: false,
    updatedAt: new Date().toISOString()
  };
  await wsStore.setJSON(BLOB_KEYS.USERS, users);
  return jsonResponse({ ok: true, message: 'Password berhasil diperbarui.' }, 200);
}

async function handleConfigureDrive(user, body, wsStore, env, fetchImpl) {
  if (user.role !== 'admin') {
    return jsonResponse({ ok: false, error: 'Hanya Administrator yang dapat mengatur konfigurasi Google Drive Bridge.' }, 403);
  }

  const current = (await wsStore.get(BLOB_KEYS.DRIVE_CONFIG, { type: 'json' })) || {};
  const next = {
    ...current,
    ...(body.webhookUrl !== undefined ? { webhookUrl: String(body.webhookUrl).trim() } : {}),
    ...(body.webhookSecret !== undefined && String(body.webhookSecret).trim() ? { webhookSecret: String(body.webhookSecret).trim() } : {}),
    ...(body.rootFolderId ? { rootFolderId: String(body.rootFolderId).trim() } : {})
  };
  await wsStore.setJSON(BLOB_KEYS.DRIVE_CONFIG, next);

  const testRes = await callGasBridge(wsStore, env, 'ping', {}, fetchImpl);
  const { publicStatus } = await getDriveConfigSafe(wsStore, env);
  return jsonResponse({
    ok: testRes.ok,
    driveStatus: publicStatus,
    error: testRes.ok ? '' : testRes.error
  }, testRes.ok ? 200 : 502);
}

async function handleSyncDrive(user, unitId, body, wsStore, env, fetchImpl) {
  const defaults = getUnitDefaultsSnapshot(unitId);
  const [outgoingList, incomingList, generalDocsList, generalDocFoldersList, studentCasesList, letterVault, kopGallery, schoolProfile, apiVault] = await Promise.all([
    getUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.INCOMING_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOC_FOLDERS, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.STUDENT_CASES, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.KOP_GALLERY, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' }),
    wsStore.get(BLOB_KEYS.API_VAULT, { type: 'json' })
  ]);

  if (body.mode === 'single_outgoing' && body.outgoingId) {
    const { target, targetUnitId, list } = await findOutgoingItemWithUnit(wsStore, user, unitId, String(body.outgoingId).trim());
    if (!target) return jsonResponse({ ok: false, error: 'Surat tidak ditemukan.' }, 404);
    const targetSchoolProfile = targetUnitId === unitId
      ? (schoolProfile || defaults.schoolProfile)
      : ((await getUnitBlob(wsStore, targetUnitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' })) || getUnitDefaultsSnapshot(targetUnitId).schoolProfile);
    const gasRes = await callGasBridge(wsStore, env, 'archive_outgoing', {
      unitId: targetUnitId,
      schoolName: targetSchoolProfile.schoolName,
      item: target,
      docxBase64: body.docxBase64 || '',
      actorUsername: user.username
    }, fetchImpl);
    if (!gasRes.ok) {
      return jsonResponse({ ok: false, error: gasRes.error || 'Gagal kirim ke Drive.' }, 502);
    }
    const updated = list.map(i => (
      i.id === target.id
        ? {
            ...i,
            driveSynced: true,
            driveDocxFileId: gasRes.data.driveDocxFileId || i.driveDocxFileId,
            driveDocxUrl: gasRes.data.driveDocxUrl || i.driveDocxUrl,
            driveJsonFileId: gasRes.data.driveJsonFileId || i.driveJsonFileId,
            driveJsonUrl: gasRes.data.driveJsonUrl || i.driveJsonUrl
          }
        : i
    ));
    await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, updated);
    await bumpSyncMeta(wsStore, 'outgoing_drive_synced', updated, targetUnitId);
    const { publicStatus } = await getDriveConfigSafe(wsStore, env);
    return jsonResponse({ ok: true, unitId: targetUnitId, item: updated.find(i => i.id === target.id), driveStatus: publicStatus }, 200);
  }

  const backupSnapshot = {
    unitId,
    exportedAt: new Date().toISOString(),
    exportedBy: user.username,
    schoolProfile: schoolProfile || defaults.schoolProfile,
    outgoingLetters: (Array.isArray(outgoingList) ? outgoingList : []).map(({ manageToken, qrDataUrl, ...rest }) => rest),
    incomingLetters: (Array.isArray(incomingList) ? incomingList : []).map(({ previewThumbDataUrl, ...rest }) => rest),
    generalDocuments: Array.isArray(generalDocsList) ? generalDocsList : [],
    generalDocFolders: Array.isArray(generalDocFoldersList) ? generalDocFoldersList : [],
    studentCases: Array.isArray(studentCasesList) ? studentCasesList : [],
    letterVault: Array.isArray(letterVault) ? letterVault : [],
    kopGalleryCount: Array.isArray(kopGallery) ? kopGallery.length : 0,
    apiVaultCount: Array.isArray(apiVault?.items) ? apiVault.items.length : 0
  };

  const backupRes = await callGasBridge(wsStore, env, 'backup_snapshot', {
    unitId,
    schoolName: (schoolProfile || defaults.schoolProfile).schoolName,
    snapshot: backupSnapshot,
    actorUsername: user.username
  }, fetchImpl);
  const { publicStatus } = await getDriveConfigSafe(wsStore, env);

  return jsonResponse({
    ok: backupRes.ok,
    unitId,
    driveStatus: publicStatus,
    backupFileUrl: backupRes.data?.backupFileUrl || '',
    sheetUrl: backupRes.data?.sheetUrl || '',
    error: backupRes.ok ? '' : backupRes.error
  }, backupRes.ok ? 200 : 502);
}

async function loadPollOutgoingLetters(wsStore, user, unitId) {
  const shouldMergeUnifiedSmp = unitId === 'smk' && normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  const [primaryOutgoing, smpOutgoing] = await Promise.all([
    getUnitBlob(wsStore, unitId, BLOB_KEYS.OUTGOING_LIST, { type: 'json' }),
    shouldMergeUnifiedSmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.OUTGOING_LIST, { type: 'json' }) : Promise.resolve(null)
  ]);
  const baseList = Array.isArray(primaryOutgoing) ? primaryOutgoing : [];
  if (!shouldMergeUnifiedSmp) {
    return sortOutgoingList(baseList).map(compactOutgoingEntryForList);
  }
  const merged = mergeCollectionById(
    baseList.map(i => ({ ...i, unitId: i?.unitId || 'smk' })),
    (Array.isArray(smpOutgoing) ? smpOutgoing : []).map(i => ({ ...i, unitId: i?.unitId || 'smp' }))
  );
  return sortOutgoingList(merged).map(compactOutgoingEntryForList);
}

/**
 * Polling ringan untuk status ACC/pengesahan per unit tanpa mengganggu kanvas maupun ruang kerja akun lain.
 */
async function handlePollUpdates(user, unitId, url, wsStore, env) {
  const since = Number(url.searchParams.get('since') || 0);
  const lite = url.searchParams.get('lite') === '1';
  const meta = await getSyncMeta(wsStore, unitId);

  if (since > 0 && meta.rev <= since) {
    return jsonResponse({
      ok: true,
      unitId,
      changed: false,
      rev: meta.rev,
      lastEvent: meta.lastEvent,
      pendingAccCount: meta.pendingAccCount
    }, 200);
  }

  if (lite) {
    const [permissions, sortedOutgoing] = await Promise.all([
      getEffectivePermissions(wsStore, unitId),
      loadPollOutgoingLetters(wsStore, user, unitId)
    ]);
    const pendingAccCount = sortedOutgoing.filter(
      i => i?.verificationStatus === 'pending_acc' || i?.accStatus === 'pending'
    ).length;

    return jsonResponse({
      ok: true,
      unitId,
      lite: true,
      changed: true,
      rev: meta.rev,
      lastEvent: meta.lastEvent,
      pendingAccCount,
      permissions,
      workspace: {
        unitId,
        outgoingLetters: sortedOutgoing
      },
      syncedAt: new Date().toISOString()
    }, 200);
  }

  const defaults = getUnitDefaultsSnapshot(unitId);
  const shouldMergeUnifiedSmp = unitId === 'smk' && normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  const [
    permissions,
    sortedOutgoing,
    incomingList,
    generalDocsList,
    generalDocFoldersList,
    driveCfg,
    schoolProfile,
    kopGallery,
    letterVault,
    apiVault,
    studentCasesList,
    smpIncomingList,
    smpGeneralDocsList,
    smpCasesList
  ] = await Promise.all([
    getEffectivePermissions(wsStore, unitId),
    loadPollOutgoingLetters(wsStore, user, unitId),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.INCOMING_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOC_FOLDERS, { type: 'json' }),
    getDriveConfigSafe(wsStore, env),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.KOP_GALLERY, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.LETTER_VAULT, { type: 'json' }),
    wsStore.get(BLOB_KEYS.API_VAULT, { type: 'json' }),
    getUnitBlob(wsStore, unitId, BLOB_KEYS.STUDENT_CASES, { type: 'json' }),
    shouldMergeUnifiedSmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.INCOMING_LIST, { type: 'json' }) : Promise.resolve(null),
    shouldMergeUnifiedSmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' }) : Promise.resolve(null),
    shouldMergeUnifiedSmp ? getUnitBlob(wsStore, 'smp', BLOB_KEYS.STUDENT_CASES, { type: 'json' }) : Promise.resolve(null)
  ]);

  const rawIncoming = shouldMergeUnifiedSmp
    ? mergeCollectionById(
        Array.isArray(incomingList) ? incomingList : [],
        (Array.isArray(smpIncomingList) ? smpIncomingList : []).map(i => ({ ...i, unitId: i?.unitId || 'smp' }))
      )
    : (Array.isArray(incomingList) ? incomingList : []);
  const rawGeneralDocs = shouldMergeUnifiedSmp
    ? mergeCollectionById(
        Array.isArray(generalDocsList) ? generalDocsList : [],
        (Array.isArray(smpGeneralDocsList) ? smpGeneralDocsList : []).map(d => ({ ...d, unitId: d?.unitId || 'smp' }))
      )
    : (Array.isArray(generalDocsList) ? generalDocsList : []);
  const rawStudentCases = shouldMergeUnifiedSmp
    ? mergeCollectionById(
        Array.isArray(studentCasesList) ? studentCasesList : [],
        (Array.isArray(smpCasesList) ? smpCasesList : []).map(c => ({ ...c, unitId: c?.unitId || 'smp' }))
      )
    : (Array.isArray(studentCasesList) ? studentCasesList : []);

  const sortedIncoming = sortIncomingLetters(rawIncoming, 'newest');
  const sortedGeneralDocs = filterAndSortGeneralDocs(rawGeneralDocs, { sortBy: 'newest' });
  const pendingAccCount = sortedOutgoing.filter(
    i => i?.verificationStatus === 'pending_acc' || i?.accStatus === 'pending'
  ).length;

  return jsonResponse({
    ok: true,
    unitId,
    changed: true,
    rev: meta.rev,
    lastEvent: meta.lastEvent,
    pendingAccCount,
    permissions,
    driveStatus: driveCfg.publicStatus,
    workspace: {
      unitId,
      schoolProfile: schoolProfile || defaults.schoolProfile,
      kopGallery: (Array.isArray(kopGallery) && kopGallery.length > 0) ? kopGallery : defaults.kopGallery,
      letterVault: Array.isArray(letterVault) ? letterVault : null,
      apiVault: apiVault?.items ? apiVault : null,
      outgoingLetters: sortedOutgoing,
      incomingLetters: sortedIncoming,
      generalDocuments: sortedGeneralDocs,
      generalDocFolders: Array.isArray(generalDocFoldersList) ? generalDocFoldersList : [],
      studentCases: rawStudentCases
    },
    syncedAt: new Date().toISOString()
  }, 200);
}

/**
 * Mengajukan permintaan ACC Kepala Sekolah untuk surat keluar yang belum disahkan QR.
 */
async function handleRequestAcc(user, unitId, body, wsStore, env, fetchImpl) {
  const itemId = String(body.outgoingId || '').trim();
  const requestedRole = String(body.signerRole || 'kepala_sekolah').trim();
  const requestNote = String(body.requestNote || '').trim().slice(0, 240);
  const defaults = getUnitDefaultsSnapshot(unitId);

  const { target, targetUnitId, list } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }
  const storedSchoolProfile = await getUnitBlob(wsStore, targetUnitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' });
  const schoolProfile = storedSchoolProfile || getUnitDefaultsSnapshot(targetUnitId).schoolProfile;
  if (target.verificationStatus === 'sah') {
    return jsonResponse({ ok: false, error: 'Surat ini sudah berstatus SAH dan memiliki QR verifikasi.' }, 400);
  }

  const signerInfo = buildSignerSelectionInfo(schoolProfile, requestedRole);
  const nowIso = new Date().toISOString();
  const nextTitle = body.title ? String(body.title).trim().slice(0, 200) : target.title;
  const nextNomor = body.nomorSurat ? String(body.nomorSurat).trim().slice(0, 120) : target.nomorSurat;
  const nextRecipient = body.recipientName ? String(body.recipientName).trim().slice(0, 180) : target.recipientName;
  const nextPerihal = body.perihal ? String(body.perihal).trim().slice(0, 200) : target.perihal;
  const nextTanggal = body.tanggalSurat ? String(body.tanggalSurat).trim().slice(0, 80) : target.tanggalSurat;
  const nextSummary = body.summary !== undefined ? String(body.summary).trim().slice(0, 260) : target.summary;
  const nextSnapshot = body.documentSnapshot && typeof body.documentSnapshot === 'object'
    ? body.documentSnapshot
    : target.documentSnapshot;

  const updatedItem = {
    ...target,
    unitId: targetUnitId,
    title: nextTitle,
    nomorSurat: nextNomor,
    recipientName: nextRecipient,
    perihal: nextPerihal,
    tanggalSurat: nextTanggal,
    summary: nextSummary,
    documentSnapshot: nextSnapshot,
    signerRole: signerInfo.signerRole,
    signerTitle: signerInfo.signerTitle || target.signerTitle,
    signerName: signerInfo.signerName || target.signerName,
    signerNip: signerInfo.signerNip ?? target.signerNip,
    verificationStatus: 'pending_acc',
    accStatus: 'pending',
    isVerifiedSah: false,
    requestedBy: user.username,
    requestedByName: user.displayName || user.username,
    requestedByRole: user.role,
    requestedAt: nowIso,
    requestNote,
    rejectedAt: null,
    rejectedReason: '',
    revokedAt: null,
    revokedReason: '',
    cloudSynced: true
  };

  const nextList = sortOutgoingList(list.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'acc_requested', nextList, targetUnitId);

  const gasRes = await callGasBridge(wsStore, env, 'update_outgoing_status', {
    unitId: targetUnitId,
    schoolName: schoolProfile.schoolName,
    item: updatedItem,
    statusAction: 'MINTA_ACC',
    actorUsername: user.username,
    note: requestNote || 'Menunggu ACC Kepala Sekolah'
  }, fetchImpl);

  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    syncRev: syncMeta.rev,
    driveSync: gasRes
  }, 200);
}

/**
 * Kepala Sekolah atau Admin meng-ACC antrean surat, menerbitkan barcode QR & arsip Drive.
 */
async function handleApproveAcc(user, unitId, body, wsStore, verifyStore, env, fetchImpl) {
  if (user.role !== 'kepsek' && user.role !== 'admin') {
    return jsonResponse({ ok: false, error: 'Hanya Kepala Sekolah atau Administrator yang dapat meng-ACC dan menerbitkan Barcode QR.' }, 403);
  }

  const itemId = String(body.outgoingId || '').trim();
  const { target, targetUnitId, list } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Surat antrean ACC tidak ditemukan.' }, 404);
  }
  const defaults = getUnitDefaultsSnapshot(targetUnitId);
  const storedSchool = await getUnitBlob(wsStore, targetUnitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' });

  const letterUnitId = resolveOutgoingLetterUnit({
    entry: target,
    payload: body.verificationPayload || null,
    schoolProfile: body.schoolProfile,
    fallbackUnitId: targetUnitId
  });
  const school = await resolveEffectiveUnitSchool(wsStore, targetUnitId, letterUnitId, storedSchool, body.schoolProfile, defaults);
  const finalSignerRole = String(body.signerRole || target.signerRole || 'kepala_sekolah').trim();

  const payload = body.verificationPayload?.verificationId
    ? { ...body.verificationPayload }
    : (() => {
        const vId = target.verificationId || buildVerificationId(target.typeCode || 'TU', target.year);
        const vUrl = target.verificationUrl || buildVerificationUrl(vId, body.verificationOrigin || undefined);
        return buildVerificationPayload({
          entry: { ...target, unitId: letterUnitId },
          school,
          signerRole: finalSignerRole,
          verificationId: vId,
          manageToken: target.manageToken || undefined,
          verificationUrl: vUrl
        });
      })();
  payload.unitId = letterUnitId;
  if (!payload.schoolName) payload.schoolName = school.schoolName;
  if (!payload.schoolNpsn && school.npsn) payload.schoolNpsn = school.npsn;
  if (!payload.signerSignatureImage && (payload.signerRole || finalSignerRole) !== 'tata_usaha') {
    payload.signerSignatureImage = sanitizeSignatureDataUrl(school?.principalSignatureImage || '');
  }
  if (!payload.principalName) {
    payload.principalName = school?.principalName;
  }

  const qrDataUrl = body.qrDataUrl || generateQrPngDataUrl(payload.verificationUrl);
  const pubRec = buildPublicVerificationRecord(payload, user, false);
  pubRec.unitId = letterUnitId;
  try {
    const hmacSecret = await resolveServerHmacSecret(wsStore, env);
    const seal = computeVerificationSeal(pubRec, hmacSecret);
    pubRec.docFingerprint = seal.docFingerprint;
    if (seal.signatureMac) pubRec.signatureMac = seal.signatureMac;
  } catch {}
  await verifyStore.setJSON(pubRec.verificationId, pubRec);

  let updatedSnapshot = target.documentSnapshot ? JSON.parse(JSON.stringify(target.documentSnapshot)) : null;
  let docxBase64 = String(body.docxBase64 || '');

  if (updatedSnapshot && Array.isArray(updatedSnapshot.blocks) && updatedSnapshot.blocks.length > 0) {
    updatedSnapshot = applySignatureModeToDocModel(updatedSnapshot, {
      mode: 'qr',
      qrDataUrl,
      verificationUrl: payload.verificationUrl,
      signerRole: payload.signerRole,
      school,
      signerInfo: payload,
      syncSignerFields: true
    });
    if (!docxBase64) {
      try {
        const bytes = await renderDocx(updatedSnapshot, 'uint8array');
        docxBase64 = Buffer.from(bytes).toString('base64');
      } catch (err) {
        console.warn('[approve_acc] Gagal merender ulang DOCX QR di server:', err?.message || err);
      }
    }
  }

  const nowIso = new Date().toISOString();
  const updatedItem = {
    ...target,
    unitId: letterUnitId,
    signerRole: payload.signerRole || finalSignerRole,
    signerTitle: payload.signerTitle || target.signerTitle,
    signerName: payload.signerName || target.signerName,
    signerNip: payload.signerNip ?? target.signerNip,
    verificationStatus: 'sah',
    accStatus: 'approved',
    isVerifiedSah: true,
    verificationId: payload.verificationId,
    verificationUrl: payload.verificationUrl,
    qrDataUrl,
    manageToken: payload.manageToken || target.manageToken || '',
    verificationStatement: payload.verificationStatement || '',
    verificationDetails: payload.details || [],
    documentSnapshot: updatedSnapshot,
    approvedBy: user.username,
    approvedByName: user.displayName || user.username,
    approvedByRole: user.role,
    approvedAt: nowIso,
    authorizedBy: user.username,
    authorizedByRole: user.role,
    authorizedAt: nowIso,
    delegatedByKepsek: false,
    rejectedAt: null,
    rejectedReason: '',
    revokedAt: null,
    revokedReason: '',
    cloudSynced: true
  };

  let nextList = sortOutgoingList(list.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  let syncMeta = await bumpSyncMeta(wsStore, 'acc_approved', nextList, targetUnitId);

  let gasRes;
  if (docxBase64) {
    gasRes = await callGasBridge(wsStore, env, 'archive_outgoing', {
      unitId: letterUnitId,
      schoolName: school.schoolName || defaults.schoolProfile.schoolName,
      item: updatedItem,
      docxBase64,
      actorUsername: user.username
    }, fetchImpl, { timeoutMs: 6000 });
    if (gasRes.ok && gasRes.data) {
      updatedItem.driveSynced = true;
      updatedItem.driveDocxFileId = gasRes.data.driveDocxFileId || updatedItem.driveDocxFileId || '';
      updatedItem.driveDocxUrl = gasRes.data.driveDocxUrl || updatedItem.driveDocxUrl || '';
      updatedItem.driveJsonFileId = gasRes.data.driveJsonFileId || updatedItem.driveJsonFileId || '';
      updatedItem.driveJsonUrl = gasRes.data.driveJsonUrl || updatedItem.driveJsonUrl || '';
      nextList = sortOutgoingList(list.map(i => (i.id === itemId ? updatedItem : i)));
      await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
      syncMeta = await bumpSyncMeta(wsStore, 'acc_approved', nextList, targetUnitId);
    }
  } else {
    gasRes = await callGasBridge(wsStore, env, 'update_outgoing_status', {
      unitId: letterUnitId,
      schoolName: school.schoolName || defaults.schoolProfile.schoolName,
      item: updatedItem,
      statusAction: 'ACC_KEPSEK_SAH',
      actorUsername: user.username,
      note: `Di-ACC resmi oleh ${user.displayName || user.username}`
    }, fetchImpl, { timeoutMs: 6000 });
  }

  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    verification: stripVerificationSecrets(pubRec),
    syncRev: syncMeta.rev,
    driveSync: gasRes
  }, 200);
}

/**
 * Kepala Sekolah atau Admin menolak permintaan ACC agar TU dapat merevisi surat.
 */
async function handleRejectAcc(user, unitId, body, wsStore, env, fetchImpl) {
  if (user.role !== 'kepsek' && user.role !== 'admin') {
    return jsonResponse({ ok: false, error: 'Hanya Kepala Sekolah atau Administrator yang dapat menolak pengajuan ACC.' }, 403);
  }

  const itemId = String(body.outgoingId || '').trim();
  const reason = String(body.reason || '').trim().slice(0, 300) || 'Perlu revisi oleh TU sebelum pengesahan Kepala Sekolah.';
  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Surat antrean ACC tidak ditemukan.' }, 404);
  }
  const defaults = getUnitDefaultsSnapshot(targetUnitId);

  const nowIso = new Date().toISOString();
  const updatedItem = {
    ...target,
    verificationStatus: 'rejected',
    accStatus: 'rejected',
    isVerifiedSah: false,
    rejectedBy: user.username,
    rejectedByName: user.displayName || user.username,
    rejectedByRole: user.role,
    rejectedAt: nowIso,
    rejectedReason: reason,
    cloudSynced: true
  };

  const nextList = sortOutgoingList(existingList.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'acc_rejected', nextList, targetUnitId);

  const gasRes = await callGasBridge(wsStore, env, 'update_outgoing_status', {
    unitId: targetUnitId,
    schoolName: defaults.schoolProfile.schoolName,
    item: updatedItem,
    statusAction: 'TOLAK_ACC',
    actorUsername: user.username,
    note: reason
  }, fetchImpl);

  return jsonResponse({
    ok: true,
    unitId: targetUnitId,
    item: updatedItem,
    syncRev: syncMeta.rev,
    driveSync: gasRes
  }, 200);
}

/**
 * Membatalkan pengajuan ACC yang masih menunggu (kembali ke status non-QR).
 */
async function handleCancelAcc(user, unitId, body, wsStore) {
  const itemId = String(body.outgoingId || '').trim();
  const { target, targetUnitId, list: existingList } = await findOutgoingItemWithUnit(wsStore, user, unitId, itemId);
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Keluar tidak ditemukan.' }, 404);
  }

  const isOwner = target.requestedBy === user.username || target.recordedBy === user.username;
  if (!isOwner && user.role !== 'admin' && user.role !== 'kepsek') {
    return jsonResponse({ ok: false, error: 'Anda tidak berwenang membatalkan pengajuan ACC surat ini.' }, 403);
  }
  if (target.verificationStatus !== 'pending_acc' && target.accStatus !== 'pending') {
    return jsonResponse({ ok: false, error: 'Pengajuan ACC surat ini sudah diproses atau tidak dalam status menunggu.' }, 400);
  }

  const updatedItem = {
    ...target,
    verificationStatus: 'unverified',
    accStatus: 'cancelled',
    isVerifiedSah: false,
    cancelledAt: new Date().toISOString(),
    cancelledBy: user.username,
    cloudSynced: true
  };

  const nextList = sortOutgoingList(existingList.map(i => (i.id === itemId ? updatedItem : i)));
  await setUnitBlob(wsStore, targetUnitId, BLOB_KEYS.OUTGOING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'acc_cancelled', nextList, targetUnitId);

  return jsonResponse({ ok: true, unitId: targetUnitId, item: updatedItem, syncRev: syncMeta.rev }, 200);
}

function detectGasDriveErrorFlags(gasRes) {
  const errStr = String(gasRes?.error || gasRes?.data?.error || '');
  const driveFileId = String(gasRes?.data?.driveFileId || gasRes?.data?.fileId || '').trim();
  const driveUrl = String(gasRes?.data?.driveUrl || gasRes?.data?.fileUrl || gasRes?.data?.webViewLink || gasRes?.data?.url || '').trim();
  const driveDownloadUrl = String(gasRes?.data?.driveDownloadUrl || gasRes?.data?.downloadUrl || '').trim();
  const driveFolderUrl = String(gasRes?.data?.driveFolderUrl || gasRes?.driveFolderUrl || '').trim();
  const needGasUpdate = /aksi tidak dikenali|unknown action|not recognized|unsupported action/i.test(errStr)
    || (Boolean(gasRes?.ok) && !driveFileId && !driveUrl);
  const driveQuotaExceeded = Boolean(gasRes?.quotaExceeded || gasRes?.data?.quotaExceeded)
    || /limit exceeded:\s*drive|service invoked too many times|quota|rate limit/i.test(errStr);
  return {
    driveFileId,
    driveUrl,
    driveDownloadUrl,
    driveFolderUrl,
    needGasUpdate,
    driveQuotaExceeded,
    errStr
  };
}

const SERVER_MAX_INCOMING_BASE64_LEN = 14_500_000; // ~10.4 MB biner (batas Surat Masuk)
const SERVER_MAX_UPLOAD_CHUNKS = 200;             // Mendukung unggah chunked Gudang Dokumen hingga ~400 MB base64
const SERVER_GAS_MAX_SAFE_BASE64_LEN = 45_000_000; // ~33 MB biner aman sebelum batas HTTP doPost Apps Script Google
const SERVER_INCOMING_CHUNK_LIMIT = 3_800_000;    // Batas aman satu respons JSON Netlify (< 6 MB)
const SERVER_INCOMING_CHUNK_SIZE = 2_800_000;

async function handleUploadIncomingChunk(user, unitId, body, wsStore) {
  const uploadId = String(body.uploadId || '').replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 64);
  const chunkIndex = Number(body.chunkIndex);
  const totalChunks = Number(body.totalChunks);
  const chunkData = String(body.chunkData || '');

  if (!uploadId || !Number.isInteger(chunkIndex) || chunkIndex < 0 || !Number.isInteger(totalChunks) || totalChunks < 1 || totalChunks > SERVER_MAX_UPLOAD_CHUNKS) {
    return jsonResponse({ ok: false, error: 'Parameter upload chunk tidak valid.' }, 400);
  }
  if (!chunkData || chunkData.length > 4_500_000) {
    return jsonResponse({ ok: false, error: 'Ukuran potongan berkas tidak valid.' }, 400);
  }

  await setUnitBlob(wsStore, unitId, `${BLOB_KEYS.INCOMING_FILE_PREFIX}chunk_${uploadId}_${chunkIndex}`, {
    chunkIndex,
    chunkData,
    uploadedBy: user.username,
    uploadedAt: new Date().toISOString()
  });

  return jsonResponse({ ok: true, uploadId, chunkIndex, totalChunks }, 200);
}

async function resolveIncomingBase64FromBodyOrChunks(unitId, body, wsStore) {
  const direct = String(body.fileBase64 || '').trim();
  if (direct) return direct;

  const uploadId = String(body.uploadId || '').replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 64);
  const totalChunks = Number(body.totalChunks) || 0;
  if (!uploadId || totalChunks < 1 || totalChunks > SERVER_MAX_UPLOAD_CHUNKS) return '';

  const parts = [];
  for (let i = 0; i < totalChunks; i++) {
    const key = `${BLOB_KEYS.INCOMING_FILE_PREFIX}chunk_${uploadId}_${i}`;
    const chunkRec = await getUnitBlob(wsStore, unitId, key, { type: 'json' });
    if (!chunkRec?.chunkData) {
      throw new Error(`Bagian berkas ke-${i + 1}/${totalChunks} tidak ditemukan di server. Silakan unggah ulang.`);
    }
    parts.push(chunkRec.chunkData);
  }

  // Bersihkan potongan sementara setelah digabung utuh
  for (let i = 0; i < totalChunks; i++) {
    const key = `${BLOB_KEYS.INCOMING_FILE_PREFIX}chunk_${uploadId}_${i}`;
    try { await deleteUnitBlob(wsStore, unitId, key); } catch {}
  }

  return parts.join('');
}

/**
 * Mencatat Surat Masuk baru (Gambar / PDF / Foto Kamera), menyimpan cadangan berkas di server,
 * dan langsung mengunggah berkas ke Google Drive melalui Apps Script Bridge (`archive_incoming`).
 */
async function handleRecordIncoming(user, unitId, body, wsStore, env, fetchImpl) {
  const defaults = getUnitDefaultsSnapshot(unitId);
  const rawEntry = body.entry || {};
  const namaSurat = String(rawEntry.namaSurat || '').trim().slice(0, 200);
  if (!namaSurat) {
    return jsonResponse({ ok: false, error: 'Nama / Judul Surat Masuk wajib diisi.' }, 400);
  }

  let fileBase64 = '';
  try {
    fileBase64 = await resolveIncomingBase64FromBodyOrChunks(unitId, body, wsStore);
  } catch (chunkErr) {
    return jsonResponse({ ok: false, error: chunkErr?.message || 'Gagal menggabungkan bagian berkas.' }, 400);
  }
  if (!fileBase64) {
    return jsonResponse({ ok: false, error: 'Berkas surat (Gambar, PDF, atau Foto) wajib dilampirkan.' }, 400);
  }
  if (fileBase64.length > SERVER_MAX_INCOMING_BASE64_LEN) {
    return jsonResponse({ ok: false, error: 'Ukuran berkas melebihi batas unggah maksimal 10 MB.' }, 400);
  }

  const existingList = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.INCOMING_LIST, { type: 'json' })) || [];
  const list = Array.isArray(existingList) ? existingList : [];
  const nowDate = new Date();
  const year = String(rawEntry.year || nowDate.getFullYear());
  const nextSeq = getNextIncomingSequence(list, year);

  const kodeSurat = String(rawEntry.kodeSurat || '').trim().slice(0, 80)
    || formatIncomingCode({ sequenceNumber: nextSeq, date: nowDate });
  const fileName = String(rawEntry.fileName || `${kodeSurat.replace(/[^a-zA-Z0-9._-]+/g, '-')}.jpg`).slice(0, 160);
  const mimeType = String(rawEntry.mimeType || 'application/octet-stream').slice(0, 100);
  const fileKind = detectIncomingFileKind(fileName, mimeType, rawEntry.captureSource || '');
  const id = String(rawEntry.id || `in-${Date.now()}-${crypto.randomBytes(3).toString('hex')}`);

  const previewThumbDataUrl = typeof rawEntry.previewThumbDataUrl === 'string' && rawEntry.previewThumbDataUrl.length <= 45000
    ? rawEntry.previewThumbDataUrl
    : '';

  const nowIso = nowDate.toISOString();
  const finalItem = {
    id,
    unitId,
    sequenceNumber: nextSeq,
    year,
    kodeSurat,
    namaSurat,
    nomorSuratAsli: String(rawEntry.nomorSuratAsli || '').trim().slice(0, 120),
    pengirim: String(rawEntry.pengirim || '').trim().slice(0, 160),
    tanggalSurat: String(rawEntry.tanggalSurat || nowIso.slice(0, 10)).slice(0, 60),
    kategori: String(rawEntry.kategori || 'Lainnya').trim().slice(0, 80),
    catatan: String(rawEntry.catatan || '').trim().slice(0, 320),
    captureSource: String(rawEntry.captureSource || (fileKind === 'pdf' ? 'upload_pdf' : 'upload_image')).slice(0, 32),
    fileKind,
    fileName,
    mimeType,
    fileSizeBytes: Number(rawEntry.fileSizeBytes) || Math.round((fileBase64.length * 3) / 4),
    previewThumbDataUrl,
    hasCloudFile: true,
    driveSynced: false,
    driveFileId: '',
    driveUrl: '',
    driveDownloadUrl: '',
    driveError: '',
    createdBy: user.username,
    createdByName: user.displayName || user.username,
    createdByRole: user.role,
    receivedAt: rawEntry.receivedAt || nowIso,
    createdAt: nowIso
  };

  // Simpan salinan berkas biner di blob terpisah agar daftar tetap ringan (<1ms poll) dan pratinjau selalu tersedia
  await setUnitBlob(wsStore, unitId, `${BLOB_KEYS.INCOMING_FILE_PREFIX}${id}`, {
    id,
    unitId,
    fileName,
    mimeType,
    fileKind,
    fileBase64,
    uploadedAt: nowIso,
    uploadedBy: user.username
  });

  // Unggah langsung ke Google Drive melalui Bridge Apps Script
  const gasRes = await callGasBridge(wsStore, env, 'archive_incoming', {
    unitId,
    schoolName: defaults.schoolProfile.schoolName,
    item: finalItem,
    fileBase64,
    fileName,
    mimeType,
    actorUsername: user.username
  }, fetchImpl);

  const {
    driveFileId,
    driveUrl,
    driveDownloadUrl,
    driveFolderUrl,
    needGasUpdate,
    driveQuotaExceeded,
    errStr
  } = detectGasDriveErrorFlags(gasRes);

  if (gasRes.ok && (driveFileId || driveUrl)) {
    finalItem.driveSynced = true;
    finalItem.driveFileId = driveFileId;
    finalItem.driveUrl = driveUrl || `https://drive.google.com/file/d/${driveFileId}/view`;
    finalItem.driveDownloadUrl = driveDownloadUrl || (driveFileId ? `https://drive.google.com/uc?export=download&id=${driveFileId}` : '');
    finalItem.driveError = '';
  } else {
    finalItem.driveSynced = false;
    finalItem.driveError = needGasUpdate
      ? 'Google Apps Script (Code.gs) belum memiliki handler archive_incoming. Silakan perbarui Web App Apps Script lalu Deploy Versi Baru.'
      : driveQuotaExceeded
      ? `Kuota Google Drive Apps Script sedang penuh sementara (${errStr || 'Limit Exceeded: Drive'}). Berkas tetap aman tersimpan di Server Cloud.`
      : (gasRes.error || 'Bridge Google Drive belum merespons.');
  }

  const nextList = sortIncomingLetters([finalItem, ...list.filter(i => i.id !== id)], 'newest');
  await setUnitBlob(wsStore, unitId, BLOB_KEYS.INCOMING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'incoming_recorded', null, unitId);
  const { publicStatus } = await getDriveConfigSafe(wsStore, env);
  let returnIncoming = nextList;
  if (normalizeUserUnitScope(user?.unitId, user?.role) === 'all') {
    const otherU = unitId === 'smp' ? 'smk' : 'smp';
    const otherList = (await getUnitBlob(wsStore, otherU, BLOB_KEYS.INCOMING_LIST, { type: 'json' })) || [];
    returnIncoming = sortIncomingLetters(
      mergeCollectionById(
        nextList,
        (Array.isArray(otherList) ? otherList : []).map(i => ({ ...i, unitId: i?.unitId || otherU }))
      ),
      'newest'
    );
  }

  return jsonResponse({
    ok: true,
    unitId,
    item: finalItem,
    incomingLetters: returnIncoming,
    syncRev: syncMeta.rev,
    driveStatus: publicStatus,
    driveSync: {
      ok: finalItem.driveSynced,
      needGasUpdate,
      driveQuotaExceeded,
      url: finalItem.driveUrl,
      folderUrl: finalItem.driveFolderUrl || '',
      error: finalItem.driveError
    }
  }, 201);
}

/**
 * Mengambil berkas lampiran Surat Masuk (Gambar/PDF/Foto) dari cloud blob untuk pratinjau atau unduhan.
 */
async function handleGetIncomingFile(user, unitId, url, wsStore) {
  const id = String(url.searchParams.get('id') || '').trim();
  if (!id) {
    return jsonResponse({ ok: false, error: 'Parameter id Surat Masuk wajib diisi.' }, 400);
  }
  let resolvedUnit = unitId;
  let fileRecord = await getUnitBlob(wsStore, resolvedUnit, `${BLOB_KEYS.INCOMING_FILE_PREFIX}${id}`, { type: 'json' });
  if ((!fileRecord || !fileRecord.fileBase64) && normalizeUserUnitScope(user?.unitId, user?.role) === 'all') {
    const altUnit = unitId === 'smp' ? 'smk' : 'smp';
    const altRecord = await getUnitBlob(wsStore, altUnit, `${BLOB_KEYS.INCOMING_FILE_PREFIX}${id}`, { type: 'json' });
    if (altRecord?.fileBase64) {
      fileRecord = altRecord;
      resolvedUnit = altUnit;
    }
  }
  if (!fileRecord || !fileRecord.fileBase64) {
    return jsonResponse({ ok: false, error: 'Berkas lampiran Surat Masuk tidak ditemukan di penyimpanan cloud.' }, 404);
  }
  unitId = resolvedUnit;

  const chunkIdxParam = url.searchParams.get('chunkIndex');
  const chunkSizeParam = Number(url.searchParams.get('chunkSize')) || SERVER_INCOMING_CHUNK_SIZE;
  const fullB64 = String(fileRecord.fileBase64);
  const safeChunkSize = Math.min(3_500_000, Math.max(500_000, chunkSizeParam));

  if (chunkIdxParam !== null) {
    const chunkIndex = Math.max(0, parseInt(chunkIdxParam, 10) || 0);
    const totalChunks = Math.ceil(fullB64.length / safeChunkSize);
    if (chunkIndex >= totalChunks) {
      return jsonResponse({ ok: false, error: 'Indeks potongan berkas di luar jangkauan.' }, 400);
    }
    return jsonResponse({
      ok: true,
      unitId,
      id: fileRecord.id,
      chunkIndex,
      totalChunks,
      chunkData: fullB64.slice(chunkIndex * safeChunkSize, (chunkIndex + 1) * safeChunkSize)
    }, 200);
  }

  if (fullB64.length > SERVER_INCOMING_CHUNK_LIMIT) {
    return jsonResponse({
      ok: true,
      unitId,
      id: fileRecord.id,
      fileName: fileRecord.fileName,
      mimeType: fileRecord.mimeType,
      fileKind: fileRecord.fileKind,
      chunked: true,
      chunkSize: safeChunkSize,
      totalChunks: Math.ceil(fullB64.length / safeChunkSize),
      totalSizeChars: fullB64.length
    }, 200);
  }

  return jsonResponse({
    ok: true,
    unitId,
    id: fileRecord.id,
    fileName: fileRecord.fileName,
    mimeType: fileRecord.mimeType,
    fileKind: fileRecord.fileKind,
    fileBase64: fileRecord.fileBase64
  }, 200);
}

/**
 * Mengunggah ulang berkas Surat Masuk yang belum tersinkron ke Google Drive.
 */
async function handleSyncIncomingDrive(user, unitId, body, wsStore, env, fetchImpl) {
  const id = String(body.incomingId || '').trim();
  if (!id) {
    return jsonResponse({ ok: false, error: 'ID Surat Masuk wajib diisi.' }, 400);
  }
  const isUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  let targetUnit = unitId;
  const existingList = (await getUnitBlob(wsStore, targetUnit, BLOB_KEYS.INCOMING_LIST, { type: 'json' })) || [];
  let list = Array.isArray(existingList) ? existingList : [];
  let target = list.find(i => i.id === id);
  if (!target && isUnified) {
    const altUnit = unitId === 'smp' ? 'smk' : 'smp';
    const altList = (await getUnitBlob(wsStore, altUnit, BLOB_KEYS.INCOMING_LIST, { type: 'json' })) || [];
    const altFound = Array.isArray(altList) ? altList.find(i => i.id === id) : null;
    if (altFound) {
      targetUnit = altUnit;
      list = altList;
      target = altFound;
    }
  }
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan Surat Masuk tidak ditemukan.' }, 404);
  }
  const defaults = getUnitDefaultsSnapshot(targetUnit);

  let fileBase64 = '';
  try {
    fileBase64 = await resolveIncomingBase64FromBodyOrChunks(unitId, body, wsStore);
  } catch (chunkErr) {
    if (targetUnit !== unitId) {
      try {
        fileBase64 = await resolveIncomingBase64FromBodyOrChunks(targetUnit, body, wsStore);
      } catch (altErr) {
        return jsonResponse({ ok: false, error: altErr?.message || 'Gagal menggabungkan bagian berkas.' }, 400);
      }
    } else {
      return jsonResponse({ ok: false, error: chunkErr?.message || 'Gagal menggabungkan bagian berkas.' }, 400);
    }
  }
  let fileName = target.fileName;
  let mimeType = target.mimeType;

  if (!fileBase64) {
    const fileRec = await getUnitBlob(wsStore, targetUnit, `${BLOB_KEYS.INCOMING_FILE_PREFIX}${id}`, { type: 'json' });
    if (fileRec?.fileBase64) {
      fileBase64 = fileRec.fileBase64;
      fileName = fileRec.fileName || fileName;
      mimeType = fileRec.mimeType || mimeType;
    }
  }
  if (!fileBase64) {
    return jsonResponse({ ok: false, error: 'Berkas biner Surat Masuk tidak tersedia untuk diunggah ulang ke Drive.' }, 404);
  }
  if (fileBase64.length > SERVER_MAX_INCOMING_BASE64_LEN) {
    return jsonResponse({ ok: false, error: 'Ukuran berkas melebihi batas maksimal 10 MB.' }, 400);
  }

  const gasRes = await callGasBridge(wsStore, env, 'archive_incoming', {
    unitId: targetUnit,
    schoolName: defaults.schoolProfile.schoolName,
    item: target,
    fileBase64,
    fileName,
    mimeType,
    actorUsername: user.username
  }, fetchImpl);

  const {
    driveFileId,
    driveUrl,
    driveDownloadUrl,
    driveFolderUrl,
    needGasUpdate,
    driveQuotaExceeded,
    errStr
  } = detectGasDriveErrorFlags(gasRes);

  if (!gasRes.ok || (!driveFileId && !driveUrl)) {
    const errMsg = needGasUpdate
      ? 'Google Apps Script (Code.gs) belum mendukung archive_incoming. Salin handler archive_incoming ke script.google.com lalu Deploy Versi Baru.'
      : driveQuotaExceeded
      ? `Kuota Google Drive Apps Script sedang terbatas (${errStr || 'Limit Exceeded: Drive'}). File tetap aman di Server Cloud — coba Kirim ke Drive lagi setelah beberapa saat atau perbarui Script Drive hemat kuota.`
      : (gasRes.error || 'Google Drive Bridge belum mengembalikan ID file untuk archive_incoming.');
    const updatedErrList = list.map(i => (i.id === id ? { ...i, driveSynced: false, driveError: errMsg } : i));
    await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.INCOMING_LIST, updatedErrList);
    return jsonResponse({
      ok: false,
      needGasUpdate,
      driveQuotaExceeded,
      error: errMsg,
      item: updatedErrList.find(i => i.id === id)
    }, driveQuotaExceeded ? 429 : 502);
  }

  const updatedItem = {
    ...target,
    driveSynced: true,
    driveFileId,
    driveUrl: driveUrl || `https://drive.google.com/file/d/${driveFileId}/view`,
    driveDownloadUrl: driveDownloadUrl || (driveFileId ? `https://drive.google.com/uc?export=download&id=${driveFileId}` : ''),
    ...(driveFolderUrl ? { driveFolderUrl } : {}),
    driveError: ''
  };
  const nextList = sortIncomingLetters(list.map(i => (i.id === id ? updatedItem : i)), 'newest');
  await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.INCOMING_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'incoming_drive_synced', null, targetUnit);
  const { publicStatus } = await getDriveConfigSafe(wsStore, env);
  let returnIncoming = nextList;
  if (isUnified) {
    const otherU = targetUnit === 'smp' ? 'smk' : 'smp';
    const otherList = (await getUnitBlob(wsStore, otherU, BLOB_KEYS.INCOMING_LIST, { type: 'json' })) || [];
    returnIncoming = sortIncomingLetters(
      mergeCollectionById(
        nextList,
        (Array.isArray(otherList) ? otherList : []).map(i => ({ ...i, unitId: i?.unitId || otherU }))
      ),
      'newest'
    );
  }

  return jsonResponse({
    ok: true,
    unitId: targetUnit,
    item: updatedItem,
    incomingLetters: returnIncoming,
    syncRev: syncMeta.rev,
    driveStatus: publicStatus
  }, 200);
}

/**
 * Menghapus catatan Surat Masuk (dan membersihkan salinan file blob terkait).
 */
async function handleDeleteIncoming(user, unitId, body, wsStore, env, fetchImpl) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const canDel = user.role === 'admin' || user.role === 'kepsek' || (user.role === 'tu' && permissions.allowTuDeleteIncoming !== false);
  if (!canDel) {
    return jsonResponse({ ok: false, error: 'Anda tidak memiliki izin menghapus arsip Surat Masuk.' }, 403);
  }
  const id = String(body.incomingId || '').trim();
  const isUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  let targetUnit = unitId;
  let list = Array.isArray(await getUnitBlob(wsStore, targetUnit, BLOB_KEYS.INCOMING_LIST, { type: 'json' }))
    ? (await getUnitBlob(wsStore, targetUnit, BLOB_KEYS.INCOMING_LIST, { type: 'json' }))
    : [];
  let target = list.find(i => i.id === id);
  if (!target && isUnified) {
    const altUnit = unitId === 'smp' ? 'smk' : 'smp';
    const altList = (await getUnitBlob(wsStore, altUnit, BLOB_KEYS.INCOMING_LIST, { type: 'json' })) || [];
    const altFound = Array.isArray(altList) ? altList.find(i => i.id === id) : null;
    if (altFound) {
      targetUnit = altUnit;
      list = altList;
      target = altFound;
    }
  }
  const nextList = list.filter(i => i.id !== id);
  await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.INCOMING_LIST, nextList);

  await deleteUnitBlob(wsStore, targetUnit, `${BLOB_KEYS.INCOMING_FILE_PREFIX}${id}`);

  if (target?.driveFileId) {
    await callGasBridge(wsStore, env, 'delete_incoming', {
      unitId: targetUnit,
      incomingId: id,
      driveFileId: target.driveFileId,
      actorUsername: user.username
    }, fetchImpl);
  }

  const syncMeta = await bumpSyncMeta(wsStore, 'incoming_deleted', null, targetUnit);
  let returnIncoming = nextList;
  if (isUnified) {
    const otherU = targetUnit === 'smp' ? 'smk' : 'smp';
    const otherList = (await getUnitBlob(wsStore, otherU, BLOB_KEYS.INCOMING_LIST, { type: 'json' })) || [];
    returnIncoming = sortIncomingLetters(mergeCollectionById(nextList, otherList), 'newest');
  }
  return jsonResponse({ ok: true, unitId: targetUnit, remaining: returnIncoming.length, incomingLetters: returnIncoming, syncRev: syncMeta.rev }, 200);
}

function sanitizeGeneralDocThumbDataUrl(raw) {
  const s = String(raw || '').trim();
  if (!s || s.length > 95_000) return '';
  if (!/^data:image\/(jpeg|jpg|png|webp);base64,[A-Za-z0-9+/=]+$/i.test(s)) {
    return '';
  }
  return s;
}

/**
 * Mencatat dokumen non-persuratan massal (PDF, Word, Excel), menyimpan biner di blob terpisah,
 * serta mengarsipkan otomatis ke Google Drive (`archive_general_doc`).
 */
async function handleRecordGeneralDoc(user, unitId, body, wsStore, env, fetchImpl) {
  const defaults = getUnitDefaultsSnapshot(unitId);
  const rawEntry = body.entry || {};
  const judul = String(rawEntry.judul || rawEntry.title || '').trim().slice(0, 200);
  if (!judul) {
    return jsonResponse({ ok: false, error: 'Judul dokumen wajib diisi.' }, 400);
  }

  let fileBase64 = '';
  try {
    fileBase64 = await resolveIncomingBase64FromBodyOrChunks(unitId, body, wsStore);
  } catch (chunkErr) {
    return jsonResponse({ ok: false, error: chunkErr?.message || 'Gagal menggabungkan bagian berkas.' }, 400);
  }
  if (!fileBase64) {
    return jsonResponse({ ok: false, error: 'Berkas dokumen wajib dilampirkan.' }, 400);
  }

  const fileName = String(rawEntry.fileName || '').trim().slice(0, 180) || 'dokumen.pdf';
  const rawMime = String(rawEntry.mimeType || '').trim().slice(0, 140);
  if (!isAllowedGeneralDocFile(fileName, rawMime)) {
    return jsonResponse({
      ok: false,
      error: `Format "${fileName}" diblokir demi keamanan sistem (file eksekusi/skrip tidak diizinkan).`
    }, 400);
  }

  const fileKind = detectGeneralDocFileKind(fileName, rawMime);
  const mimeType = getGeneralDocMimeFromName(fileName, rawMime);
  const typeGroup = detectGeneralDocTypeGroup(fileName, mimeType, fileKind);
  const existingList = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
  const list = Array.isArray(existingList) ? existingList : [];
  const nowDate = new Date();
  const year = String(rawEntry.year || nowDate.getFullYear()).slice(0, 10);
  const nextSeq = getNextGeneralDocSequence(list, year);
  const kodeDokumen = String(rawEntry.kodeDokumen || '').trim().slice(0, 80)
    || formatGeneralDocCode({ sequenceNumber: nextSeq, date: nowDate });
  const id = String(rawEntry.id || `doc-${Date.now()}-${crypto.randomBytes(3).toString('hex')}`);
  const nowIso = nowDate.toISOString();

  const finalItem = {
    id,
    unitId,
    sequenceNumber: nextSeq,
    year,
    kodeDokumen,
    judul,
    kategori: String(rawEntry.kategori || 'Umum / Lainnya').trim().slice(0, 80),
    folder: String(rawEntry.folder || '').trim().slice(0, 80),
    tags: normalizeGeneralDocTags(rawEntry.tags),
    catatan: String(rawEntry.catatan || '').trim().slice(0, 400),
    fileKind,
    typeGroup,
    fileName,
    mimeType,
    fileSizeBytes: Number(rawEntry.fileSizeBytes) || Math.round((fileBase64.length * 3) / 4),
    thumbDataUrl: fileKind === 'image' ? sanitizeGeneralDocThumbDataUrl(rawEntry.thumbDataUrl) : '',
    hasCloudFile: true,
    driveSynced: false,
    driveFileId: '',
    driveUrl: '',
    driveDownloadUrl: '',
    driveFolderUrl: '',
    driveError: '',
    createdBy: user.username,
    createdByName: user.displayName || user.username,
    createdByRole: user.role,
    uploadedAt: rawEntry.uploadedAt || nowIso,
    updatedAt: nowIso
  };

  await setUnitBlob(wsStore, unitId, `${BLOB_KEYS.GENERAL_DOC_FILE_PREFIX}${id}`, {
    id,
    unitId,
    fileName,
    mimeType,
    fileKind,
    fileBase64,
    uploadedAt: nowIso,
    uploadedBy: user.username
  });

  let needGasUpdate = false;
  let driveQuotaExceeded = false;

  if (fileBase64.length > SERVER_GAS_MAX_SAFE_BASE64_LEN) {
    finalItem.driveSynced = false;
    finalItem.driveError = 'Berkas berhasil disimpan penuh di Server Cloud, namun ukurannya melebihi batas kirim langsung Google Apps Script (~33 MB). Gunakan fitur Kompres jika ingin menyinkronkan ke Google Drive.';
  } else {
    const gasRes = await callGasBridge(wsStore, env, 'archive_general_doc', {
      unitId,
      schoolName: defaults.schoolProfile.schoolName,
      item: finalItem,
      fileBase64,
      fileName,
      mimeType,
      actorUsername: user.username
    }, fetchImpl);

    const flags = detectGasDriveErrorFlags(gasRes);
    needGasUpdate = flags.needGasUpdate;
    driveQuotaExceeded = flags.driveQuotaExceeded;

    if (gasRes.ok && (flags.driveFileId || flags.driveUrl)) {
      finalItem.driveSynced = true;
      finalItem.driveFileId = flags.driveFileId;
      finalItem.driveUrl = flags.driveUrl || `https://drive.google.com/file/d/${flags.driveFileId}/view`;
      finalItem.driveDownloadUrl = flags.driveDownloadUrl || (flags.driveFileId ? `https://drive.google.com/uc?export=download&id=${flags.driveFileId}` : '');
      finalItem.driveFolderUrl = flags.driveFolderUrl;
      finalItem.driveError = '';
    } else {
      finalItem.driveSynced = false;
      finalItem.driveError = needGasUpdate
        ? 'Google Apps Script (Code.gs) belum memiliki handler archive_general_doc. Perbarui script Apps Script lalu Deploy Versi Baru.'
        : driveQuotaExceeded
        ? `Kuota Google Drive Apps Script sedang penuh sementara (${flags.errStr || 'Limit Exceeded: Drive'}). Berkas tetap aman tersimpan di Server Cloud.`
        : (gasRes.error || 'Bridge Google Drive belum merespons.');
    }
  }

  const nextList = filterAndSortGeneralDocs([finalItem, ...list.filter(d => d.id !== id)], { sortBy: 'newest' });
  await setUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOCS_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'general_doc_recorded', null, unitId);
  const { publicStatus } = await getDriveConfigSafe(wsStore, env);
  let returnDocs = nextList;
  if (normalizeUserUnitScope(user?.unitId, user?.role) === 'all') {
    const otherU = unitId === 'smp' ? 'smk' : 'smp';
    const otherList = (await getUnitBlob(wsStore, otherU, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
    returnDocs = filterAndSortGeneralDocs(
      mergeCollectionById(
        nextList,
        (Array.isArray(otherList) ? otherList : []).map(d => ({ ...d, unitId: d?.unitId || otherU }))
      ),
      { sortBy: 'newest' }
    );
  }

  return jsonResponse({
    ok: true,
    unitId,
    item: finalItem,
    generalDocuments: returnDocs,
    syncRev: syncMeta.rev,
    driveStatus: publicStatus,
    driveSync: {
      ok: finalItem.driveSynced,
      needGasUpdate,
      driveQuotaExceeded,
      url: finalItem.driveUrl,
      folderUrl: finalItem.driveFolderUrl || '',
      error: finalItem.driveError
    }
  }, 201);
}

/**
 * Mengambil berkas biner dokumen non-persuratan (PDF/Word/Excel) dari cloud blob (mendukung chunked GET).
 */
async function handleGetGeneralDocFile(user, unitId, url, wsStore) {
  const id = String(url.searchParams.get('id') || '').trim();
  if (!id) {
    return jsonResponse({ ok: false, error: 'Parameter id dokumen wajib diisi.' }, 400);
  }
  let resolvedUnit = unitId;
  let fileRecord = await getUnitBlob(wsStore, resolvedUnit, `${BLOB_KEYS.GENERAL_DOC_FILE_PREFIX}${id}`, { type: 'json' });
  if ((!fileRecord || !fileRecord.fileBase64) && normalizeUserUnitScope(user?.unitId, user?.role) === 'all') {
    const altUnit = unitId === 'smp' ? 'smk' : 'smp';
    const altRecord = await getUnitBlob(wsStore, altUnit, `${BLOB_KEYS.GENERAL_DOC_FILE_PREFIX}${id}`, { type: 'json' });
    if (altRecord?.fileBase64) {
      fileRecord = altRecord;
      resolvedUnit = altUnit;
    }
  }
  if (!fileRecord || !fileRecord.fileBase64) {
    return jsonResponse({ ok: false, error: 'Berkas dokumen tidak ditemukan di penyimpanan cloud.' }, 404);
  }
  unitId = resolvedUnit;

  const chunkIdxParam = url.searchParams.get('chunkIndex');
  const chunkSizeParam = Number(url.searchParams.get('chunkSize')) || SERVER_INCOMING_CHUNK_SIZE;
  const fullB64 = String(fileRecord.fileBase64);
  const safeChunkSize = Math.min(3_500_000, Math.max(500_000, chunkSizeParam));

  if (chunkIdxParam !== null) {
    const chunkIndex = Math.max(0, parseInt(chunkIdxParam, 10) || 0);
    const totalChunks = Math.ceil(fullB64.length / safeChunkSize);
    if (chunkIndex >= totalChunks) {
      return jsonResponse({ ok: false, error: 'Indeks potongan berkas di luar jangkauan.' }, 400);
    }
    return jsonResponse({
      ok: true,
      unitId,
      id: fileRecord.id,
      chunkIndex,
      totalChunks,
      chunkData: fullB64.slice(chunkIndex * safeChunkSize, (chunkIndex + 1) * safeChunkSize)
    }, 200);
  }

  if (fullB64.length > SERVER_INCOMING_CHUNK_LIMIT) {
    return jsonResponse({
      ok: true,
      unitId,
      id: fileRecord.id,
      fileName: fileRecord.fileName,
      mimeType: fileRecord.mimeType,
      fileKind: fileRecord.fileKind,
      chunked: true,
      chunkSize: safeChunkSize,
      totalChunks: Math.ceil(fullB64.length / safeChunkSize),
      totalSizeChars: fullB64.length
    }, 200);
  }

  return jsonResponse({
    ok: true,
    unitId,
    id: fileRecord.id,
    fileName: fileRecord.fileName,
    mimeType: fileRecord.mimeType,
    fileKind: fileRecord.fileKind,
    fileBase64: fileRecord.fileBase64
  }, 200);
}

/**
 * Memperbarui metadata dokumen (judul, kategori, folder, tahun, tags, catatan) tunggal maupun massal (`docIds`).
 */
async function handleUpdateGeneralDoc(user, unitId, body, wsStore) {
  const targetIds = Array.isArray(body.docIds) && body.docIds.length > 0
    ? body.docIds.map(x => String(x || '').trim()).filter(Boolean)
    : [String(body.docId || body.id || '').trim()].filter(Boolean);
  if (targetIds.length === 0) {
    return jsonResponse({ ok: false, error: 'ID dokumen wajib diisi.' }, 400);
  }
  const targetSet = new Set(targetIds);
  const isUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  const unitsToInspect = isUnified ? [unitId, unitId === 'smp' ? 'smk' : 'smp'] : [unitId];
  const listsByUnit = new Map();
  let totalMatched = 0;

  for (const uCheck of unitsToInspect) {
    const raw = (await getUnitBlob(wsStore, uCheck, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
    const arr = Array.isArray(raw) ? raw : [];
    listsByUnit.set(uCheck, arr);
    totalMatched += arr.filter(d => targetSet.has(d?.id)).length;
  }
  if (totalMatched === 0) {
    return jsonResponse({ ok: false, error: 'Dokumen tidak ditemukan di Gudang Dokumen.' }, 404);
  }

  const patch = (body.patch && typeof body.patch === 'object') ? body.patch : body;
  const nowIso = new Date().toISOString();
  const isSingle = targetSet.size === 1;

  const applyDocPatch = (item) => {
    if (!targetSet.has(item?.id)) return item;
    const nextItem = { ...item, updatedAt: nowIso, updatedBy: user.username };
    if (isSingle && patch.judul !== undefined) {
      const nextTitle = String(patch.judul || '').trim().slice(0, 200);
      if (nextTitle) nextItem.judul = nextTitle;
    }
    if (patch.kategori !== undefined) {
      nextItem.kategori = String(patch.kategori || 'Umum / Lainnya').trim().slice(0, 80);
    }
    if (patch.folder !== undefined) {
      nextItem.folder = String(patch.folder || '').trim().slice(0, 80);
    }
    if (patch.year !== undefined) {
      const y = String(patch.year || '').trim().slice(0, 10);
      if (y) nextItem.year = y;
    }
    if (patch.tags !== undefined) {
      nextItem.tags = normalizeGeneralDocTags(patch.tags);
    }
    if (isSingle && patch.catatan !== undefined) {
      nextItem.catatan = String(patch.catatan || '').trim().slice(0, 400);
    }
    if (isSingle && patch.fileName !== undefined) {
      const nextFileName = String(patch.fileName || '').replace(/[\\/:*?"<>|]/g, '_').trim().slice(0, 220);
      if (nextFileName) nextItem.fileName = nextFileName;
    }
    if (isSingle && patch.thumbDataUrl !== undefined && nextItem.fileKind === 'image') {
      nextItem.thumbDataUrl = sanitizeGeneralDocThumbDataUrl(patch.thumbDataUrl);
    }
    return nextItem;
  };

  let lastSyncMeta = null;
  let resolvedSingleUnit = unitId;
  for (const uCheck of unitsToInspect) {
    const arr = listsByUnit.get(uCheck) || [];
    if (!arr.some(d => targetSet.has(d?.id))) continue;
    resolvedSingleUnit = uCheck;
    const sortedUnit = filterAndSortGeneralDocs(arr.map(applyDocPatch), { sortBy: 'newest' });
    listsByUnit.set(uCheck, sortedUnit);
    await setUnitBlob(wsStore, uCheck, BLOB_KEYS.GENERAL_DOCS_LIST, sortedUnit);
    lastSyncMeta = await bumpSyncMeta(wsStore, 'general_doc_updated', null, uCheck);
  }

  let returnDocs = listsByUnit.get(unitId) || [];
  if (isUnified) {
    const otherU = unitId === 'smp' ? 'smk' : 'smp';
    const otherArr = (listsByUnit.get(otherU) || []).map(d => ({ ...d, unitId: d?.unitId || otherU }));
    returnDocs = filterAndSortGeneralDocs(mergeCollectionById(returnDocs, otherArr), { sortBy: 'newest' });
  }

  return jsonResponse({
    ok: true,
    unitId: isSingle ? resolvedSingleUnit : unitId,
    updatedCount: totalMatched,
    item: isSingle ? returnDocs.find(d => targetSet.has(d.id)) || null : null,
    generalDocuments: returnDocs,
    syncRev: lastSyncMeta?.rev || 1
  }, 200);
}

/**
 * Mengunggah ulang berkas Gudang Dokumen ke Google Drive melalui Bridge Apps Script.
 */
async function handleSyncGeneralDocDrive(user, unitId, body, wsStore, env, fetchImpl) {
  const id = String(body.docId || body.id || '').trim();
  if (!id) {
    return jsonResponse({ ok: false, error: 'ID dokumen wajib diisi.' }, 400);
  }
  const isUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  let targetUnit = unitId;
  const existingList = (await getUnitBlob(wsStore, targetUnit, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
  let list = Array.isArray(existingList) ? existingList : [];
  let target = list.find(d => d.id === id);
  if (!target && isUnified) {
    const altUnit = unitId === 'smp' ? 'smk' : 'smp';
    const altList = (await getUnitBlob(wsStore, altUnit, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
    const altFound = Array.isArray(altList) ? altList.find(d => d.id === id) : null;
    if (altFound) {
      targetUnit = altUnit;
      list = altList;
      target = altFound;
    }
  }
  if (!target) {
    return jsonResponse({ ok: false, error: 'Dokumen tidak ditemukan.' }, 404);
  }
  const defaults = getUnitDefaultsSnapshot(targetUnit);

  let fileBase64 = '';
  try {
    fileBase64 = await resolveIncomingBase64FromBodyOrChunks(unitId, body, wsStore);
  } catch (chunkErr) {
    if (targetUnit !== unitId) {
      try {
        fileBase64 = await resolveIncomingBase64FromBodyOrChunks(targetUnit, body, wsStore);
      } catch (altErr) {
        return jsonResponse({ ok: false, error: altErr?.message || 'Gagal menggabungkan bagian berkas.' }, 400);
      }
    } else {
      return jsonResponse({ ok: false, error: chunkErr?.message || 'Gagal menggabungkan bagian berkas.' }, 400);
    }
  }
  let fileName = target.fileName;
  let mimeType = target.mimeType;

  if (!fileBase64) {
    const fileRec = await getUnitBlob(wsStore, targetUnit, `${BLOB_KEYS.GENERAL_DOC_FILE_PREFIX}${id}`, { type: 'json' });
    if (fileRec?.fileBase64) {
      fileBase64 = fileRec.fileBase64;
      fileName = fileRec.fileName || fileName;
      mimeType = fileRec.mimeType || mimeType;
    }
  }
  if (!fileBase64) {
    return jsonResponse({ ok: false, error: 'Berkas biner dokumen tidak tersedia untuk diunggah ke Drive.' }, 404);
  }
  if (fileBase64.length > SERVER_GAS_MAX_SAFE_BASE64_LEN) {
    const errMsg = 'Ukuran berkas melebihi batas kirim langsung Google Apps Script (~33 MB). Berkas tetap aman di Server Cloud; kompres berkas terlebih dahulu bila ingin mengirim ke Google Drive.';
    const updatedErrList = list.map(d => (d.id === id ? { ...d, driveSynced: false, driveError: errMsg } : d));
    await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.GENERAL_DOCS_LIST, updatedErrList);
    return jsonResponse({
      ok: false,
      error: errMsg,
      item: updatedErrList.find(d => d.id === id)
    }, 400);
  }

  const gasRes = await callGasBridge(wsStore, env, 'archive_general_doc', {
    unitId: targetUnit,
    schoolName: defaults.schoolProfile.schoolName,
    item: target,
    fileBase64,
    fileName,
    mimeType,
    actorUsername: user.username
  }, fetchImpl);

  const {
    driveFileId,
    driveUrl,
    driveDownloadUrl,
    driveFolderUrl,
    needGasUpdate,
    driveQuotaExceeded,
    errStr
  } = detectGasDriveErrorFlags(gasRes);

  if (!gasRes.ok || (!driveFileId && !driveUrl)) {
    const errMsg = needGasUpdate
      ? 'Google Apps Script (Code.gs) belum mendukung archive_general_doc. Perbarui script Apps Script lalu Deploy Versi Baru.'
      : driveQuotaExceeded
      ? `Kuota Google Drive Apps Script sedang penuh sementara (${errStr || 'Limit Exceeded: Drive'}). File tetap aman di Server Cloud.`
      : (gasRes.error || 'Google Drive Bridge belum mengembalikan ID file untuk archive_general_doc.');
    const updatedErrList = list.map(d => (d.id === id ? { ...d, driveSynced: false, driveError: errMsg } : d));
    await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.GENERAL_DOCS_LIST, updatedErrList);
    return jsonResponse({
      ok: false,
      needGasUpdate,
      driveQuotaExceeded,
      error: errMsg,
      item: updatedErrList.find(d => d.id === id)
    }, driveQuotaExceeded ? 429 : 502);
  }

  const updatedItem = {
    ...target,
    driveSynced: true,
    driveFileId,
    driveUrl: driveUrl || `https://drive.google.com/file/d/${driveFileId}/view`,
    driveDownloadUrl: driveDownloadUrl || (driveFileId ? `https://drive.google.com/uc?export=download&id=${driveFileId}` : ''),
    ...(driveFolderUrl ? { driveFolderUrl } : {}),
    driveError: ''
  };
  const nextList = filterAndSortGeneralDocs(list.map(d => (d.id === id ? updatedItem : d)), { sortBy: 'newest' });
  await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.GENERAL_DOCS_LIST, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'general_doc_drive_synced', null, targetUnit);
  const { publicStatus } = await getDriveConfigSafe(wsStore, env);
  let returnDocs = nextList;
  if (isUnified) {
    const otherU = targetUnit === 'smp' ? 'smk' : 'smp';
    const otherList = (await getUnitBlob(wsStore, otherU, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
    returnDocs = filterAndSortGeneralDocs(
      mergeCollectionById(
        nextList,
        (Array.isArray(otherList) ? otherList : []).map(d => ({ ...d, unitId: d?.unitId || otherU }))
      ),
      { sortBy: 'newest' }
    );
  }

  return jsonResponse({
    ok: true,
    unitId: targetUnit,
    item: updatedItem,
    generalDocuments: returnDocs,
    syncRev: syncMeta.rev,
    driveStatus: publicStatus
  }, 200);
}

async function loadMergedStudentCasesForUser(wsStore, user, primaryUnit, primaryList) {
  if (normalizeUserUnitScope(user?.unitId, user?.role) !== 'all') {
    return primaryList;
  }
  const otherUnit = primaryUnit === 'smp' ? 'smk' : 'smp';
  const otherRaw = (await getUnitBlob(wsStore, otherUnit, BLOB_KEYS.STUDENT_CASES, { type: 'json' })) || [];
  const otherList = Array.isArray(otherRaw) ? otherRaw.map(c => ({ ...c, unitId: c?.unitId || otherUnit })) : [];
  return mergeCollectionById(primaryList, otherList);
}

/**
 * Menyimpan atau memperbarui catatan Kasus & Pembinaan Siswa (beserta kronologi & tautan surat).
 */
async function handleSaveStudentCase(user, unitId, body, wsStore) {
  if (!['admin', 'kepsek', 'tu', 'walas'].includes(user.role)) {
    return jsonResponse({ ok: false, error: 'Peran Anda tidak diizinkan mencatat kasus siswa.' }, 403);
  }
  const rawCase = body.caseItem && typeof body.caseItem === 'object' ? body.caseItem : body;
  if (!rawCase || typeof rawCase !== 'object') {
    return jsonResponse({ ok: false, error: 'Data kasus siswa wajib diisi.' }, 400);
  }

  const isUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  const explicitRawUnit = ['smp', 'smk'].includes(String(rawCase.unitId || '').toLowerCase())
    ? String(rawCase.unitId).toLowerCase()
    : '';
  let targetUnit = explicitRawUnit && isUnified ? explicitRawUnit : unitId;
  const studentName = String(rawCase.studentName || '').trim();
  const chronology = String(rawCase.chronology || rawCase.summary || '').trim();
  if (!studentName || !chronology) {
    return jsonResponse({ ok: false, error: 'Nama siswa dan kronologi kasus wajib diisi.' }, 400);
  }

  const nowIso = new Date().toISOString();
  const itemId = String(rawCase.id || '').trim() || `case-${Date.now()}-${crypto.randomBytes(2).toString('hex')}`;
  const existingList = (await getUnitBlob(wsStore, targetUnit, BLOB_KEYS.STUDENT_CASES, { type: 'json' })) || [];
  let list = Array.isArray(existingList) ? existingList : [];
  let prevIdx = list.findIndex(c => c?.id === itemId);
  let prev = prevIdx >= 0 ? list[prevIdx] : null;
  let migratedFromUnit = '';

  if (prevIdx < 0 && isUnified && rawCase.id) {
    const altUnit = targetUnit === 'smp' ? 'smk' : 'smp';
    const altRaw = (await getUnitBlob(wsStore, altUnit, BLOB_KEYS.STUDENT_CASES, { type: 'json' })) || [];
    const altList = Array.isArray(altRaw) ? altRaw : [];
    const altIdx = altList.findIndex(c => c?.id === itemId);
    if (altIdx >= 0) {
      prev = altList[altIdx];
      if (!explicitRawUnit) {
        targetUnit = altUnit;
        list = altList;
        prevIdx = altIdx;
      } else {
        migratedFromUnit = altUnit;
        await setUnitBlob(
          wsStore,
          altUnit,
          BLOB_KEYS.STUDENT_CASES,
          altList.filter((_, idx) => idx !== altIdx)
        );
      }
    }
  }

  const normalizedSeverity = ['ringan', 'sedang', 'berat'].includes(String(rawCase.severity || '').toLowerCase())
    ? String(rawCase.severity).toLowerCase()
    : 'ringan';
  const normalizedStatus = ['baru', 'pembinaan', 'surat_tindak_lanjut', 'pemantauan', 'selesai'].includes(String(rawCase.status || '').toLowerCase())
    ? String(rawCase.status).toLowerCase()
    : 'baru';

  const cleanLogs = Array.isArray(rawCase.logs)
    ? rawCase.logs.slice(0, 80).map(l => ({
        id: String(l?.id || `log-${Date.now()}`),
        at: String(l?.at || nowIso),
        actorName: String(l?.actorName || user.displayName || user.username),
        actorRole: String(l?.actorRole || user.role),
        type: String(l?.type || 'catatan'),
        note: String(l?.note || '').slice(0, 2000),
        statusAfter: String(l?.statusAfter || ''),
        linkedNomorSurat: String(l?.linkedNomorSurat || '')
      }))
    : (prev?.logs || []);

  const cleanLinkedLetters = Array.isArray(rawCase.linkedLetters)
    ? rawCase.linkedLetters.slice(0, 30).map(x => ({
        outgoingId: String(x?.outgoingId || ''),
        nomorSurat: String(x?.nomorSurat || ''),
        typeCode: String(x?.typeCode || ''),
        title: String(x?.title || ''),
        directive: String(x?.directive || '').slice(0, 500),
        createdAt: String(x?.createdAt || nowIso),
        createdBy: String(x?.createdBy || user.username)
      }))
    : (prev?.linkedLetters || []);

  const cleanAttachments = Array.isArray(rawCase.attachments)
    ? rawCase.attachments.slice(0, 6).map(a => ({
        id: String(a?.id || `att-${Date.now()}`),
        name: String(a?.name || 'Lampiran').slice(0, 140),
        mimeType: String(a?.mimeType || ''),
        sizeBytes: Number(a?.sizeBytes) || 0,
        dataUrl: typeof a?.dataUrl === 'string' && a.dataUrl.length <= 260_000 ? a.dataUrl : '',
        addedAt: String(a?.addedAt || nowIso)
      }))
    : (prev?.attachments || []);

  const nextItem = {
    id: itemId,
    caseCode: String(rawCase.caseCode || prev?.caseCode || `KS-${String(list.length + 1).padStart(3, '0')}/${new Date().getFullYear()}`).trim(),
    unitId: targetUnit,
    studentId: String(rawCase.studentId || prev?.studentId || '').trim(),
    studentName,
    studentNis: String(rawCase.studentNis || prev?.studentNis || '').trim(),
    studentNisn: String(rawCase.studentNisn || prev?.studentNisn || '').trim(),
    studentClass: String(rawCase.studentClass || prev?.studentClass || '').trim(),
    homeroomTeacher: String(rawCase.homeroomTeacher || prev?.homeroomTeacher || '').trim(),
    parentName: String(rawCase.parentName || prev?.parentName || '').trim(),
    parentPhone: String(rawCase.parentPhone || prev?.parentPhone || '').trim(),
    studentAddress: String(rawCase.studentAddress || prev?.studentAddress || '').trim(),
    incidentDate: String(rawCase.incidentDate || prev?.incidentDate || nowIso.slice(0, 10)).trim(),
    category: String(rawCase.category || prev?.category || 'Kedisiplinan / Tata Tertib').trim(),
    severity: normalizedSeverity,
    status: normalizedStatus,
    title: String(rawCase.title || prev?.title || `${studentName} — ${rawCase.category || 'Kasus Siswa'}`).trim().slice(0, 180),
    chronology: chronology.slice(0, 8000),
    handlingPlan: String(rawCase.handlingPlan ?? prev?.handlingPlan ?? '').trim().slice(0, 3000),
    leadershipDirective: String(rawCase.leadershipDirective ?? prev?.leadershipDirective ?? '').trim().slice(0, 3000),
    directiveBy: String(rawCase.directiveBy ?? prev?.directiveBy ?? '').trim().slice(0, 120),
    isConfidential: Boolean(rawCase.isConfidential ?? prev?.isConfidential),
    logs: cleanLogs,
    linkedLetters: cleanLinkedLetters,
    attachments: cleanAttachments,
    createdAt: prev?.createdAt || rawCase.createdAt || nowIso,
    createdBy: prev?.createdBy || rawCase.createdBy || user.username,
    createdByName: prev?.createdByName || rawCase.createdByName || user.displayName || user.username,
    createdByRole: prev?.createdByRole || rawCase.createdByRole || user.role,
    updatedAt: nowIso,
    updatedBy: user.username,
    updatedByName: user.displayName || user.username
  };

  const nextList = prevIdx >= 0
    ? list.map((item, i) => (i === prevIdx ? nextItem : item))
    : [nextItem, ...list];

  await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.STUDENT_CASES, nextList);
  if (migratedFromUnit) {
    await bumpSyncMeta(wsStore, 'student_case_migrated', null, migratedFromUnit);
  }
  const syncMeta = await bumpSyncMeta(wsStore, 'student_case_saved', null, targetUnit);
  const returnCases = await loadMergedStudentCasesForUser(wsStore, user, targetUnit, nextList);

  return jsonResponse({
    ok: true,
    item: nextItem,
    studentCases: returnCases,
    syncRev: syncMeta.rev
  }, 200);
}

/**
 * Menghapus catatan kasus siswa (Admin, Kepsek, TU, atau Wali Kelas pembuat catatan).
 */
async function handleDeleteStudentCase(user, unitId, body, wsStore) {
  const caseId = String(body.caseId || body.id || '').trim();
  if (!caseId) {
    return jsonResponse({ ok: false, error: 'ID kasus siswa wajib diisi.' }, 400);
  }
  const isUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  let targetUnit = (isUnified && ['smp', 'smk'].includes(String(body.unitId || '').toLowerCase()))
    ? String(body.unitId).toLowerCase()
    : unitId;

  const rawPrimaryList = await getUnitBlob(wsStore, targetUnit, BLOB_KEYS.STUDENT_CASES, { type: 'json' });
  let list = Array.isArray(rawPrimaryList) ? rawPrimaryList : [];
  let target = list.find(c => c?.id === caseId);
  if (!target && isUnified) {
    const altUnit = targetUnit === 'smp' ? 'smk' : 'smp';
    const altList = (await getUnitBlob(wsStore, altUnit, BLOB_KEYS.STUDENT_CASES, { type: 'json' })) || [];
    const altFound = Array.isArray(altList) ? altList.find(c => c?.id === caseId) : null;
    if (altFound) {
      targetUnit = altUnit;
      list = altList;
      target = altFound;
    }
  }
  if (!target) {
    return jsonResponse({ ok: false, error: 'Catatan kasus tidak ditemukan.' }, 404);
  }

  const canDel = user.role === 'admin'
    || user.role === 'kepsek'
    || user.role === 'tu'
    || (user.role === 'walas' && String(target.createdBy || '').toLowerCase() === String(user.username || '').toLowerCase());
  if (!canDel) {
    return jsonResponse({ ok: false, error: 'Anda hanya dapat menghapus catatan kasus yang Anda buat sendiri.' }, 403);
  }

  const nextList = list.filter(c => c?.id !== caseId);
  await setUnitBlob(wsStore, targetUnit, BLOB_KEYS.STUDENT_CASES, nextList);
  const syncMeta = await bumpSyncMeta(wsStore, 'student_case_deleted', null, targetUnit);
  const returnCases = await loadMergedStudentCasesForUser(wsStore, user, targetUnit, nextList);

  return jsonResponse({
    ok: true,
    deletedId: caseId,
    studentCases: returnCases,
    syncRev: syncMeta.rev
  }, 200);
}

/**
 * Menghapus satu atau banyak dokumen Gudang Dokumen sekaligus beserta berkas blob-nya.
 */
async function handleDeleteGeneralDoc(user, unitId, body, wsStore, env, fetchImpl) {
  const permissions = await getEffectivePermissions(wsStore, unitId);
  const canDel = user.role === 'admin' || user.role === 'kepsek' || (user.role === 'tu' && permissions.allowTuDeleteIncoming !== false);
  if (!canDel) {
    return jsonResponse({ ok: false, error: 'Anda tidak memiliki izin menghapus arsip Gudang Dokumen.' }, 403);
  }

  const targetIds = Array.isArray(body.docIds) && body.docIds.length > 0
    ? body.docIds.map(x => String(x || '').trim()).filter(Boolean)
    : [String(body.docId || body.id || '').trim()].filter(Boolean);
  if (targetIds.length === 0) {
    return jsonResponse({ ok: false, error: 'ID dokumen wajib diisi.' }, 400);
  }

  const targetSet = new Set(targetIds);
  const isUnified = normalizeUserUnitScope(user?.unitId, user?.role) === 'all';
  const unitsToClean = isUnified ? [unitId, unitId === 'smp' ? 'smk' : 'smp'] : [unitId];
  const removedItems = [];
  let primaryNextList = [];

  for (const uCheck of unitsToClean) {
    const existingList = (await getUnitBlob(wsStore, uCheck, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
    const list = Array.isArray(existingList) ? existingList : [];
    const foundHere = list.filter(d => targetSet.has(d?.id));
    const keptHere = list.filter(d => !targetSet.has(d?.id));
    if (uCheck === unitId) primaryNextList = keptHere;
    if (foundHere.length > 0 || uCheck === unitId) {
      await setUnitBlob(wsStore, uCheck, BLOB_KEYS.GENERAL_DOCS_LIST, keptHere);
    }
    for (const hit of foundHere) {
      removedItems.push({ ...hit, _resolvedUnit: uCheck });
      await deleteUnitBlob(wsStore, uCheck, `${BLOB_KEYS.GENERAL_DOC_FILE_PREFIX}${hit.id}`);
    }
    if (uCheck === unitId) {
      for (const id of targetSet) {
        await deleteUnitBlob(wsStore, uCheck, `${BLOB_KEYS.GENERAL_DOC_FILE_PREFIX}${id}`);
      }
    }
  }

  for (const target of removedItems) {
    if (target?.driveFileId) {
      try {
        await callGasBridge(wsStore, env, 'delete_general_doc', {
          unitId: target._resolvedUnit || unitId,
          docId: target.id,
          driveFileId: target.driveFileId,
          actorUsername: user.username
        }, fetchImpl);
      } catch {}
    }
  }

  const syncMeta = await bumpSyncMeta(wsStore, 'general_doc_deleted', null, unitId);
  let returnDocs = primaryNextList;
  if (isUnified) {
    const otherU = unitId === 'smp' ? 'smk' : 'smp';
    const otherList = (await getUnitBlob(wsStore, otherU, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' })) || [];
    returnDocs = filterAndSortGeneralDocs(mergeCollectionById(primaryNextList, otherList), { sortBy: 'newest' });
  }
  return jsonResponse({
    ok: true,
    unitId,
    deletedCount: removedItems.length,
    remaining: returnDocs.length,
    generalDocuments: returnDocs,
    syncRev: syncMeta.rev
  }, 200);
}

/**
 * Mengambil kuota & pemakaian penyimpanan asli langsung dari akun Google Drive tertaut melalui Code.gs.
 */
async function handleGetDriveStorageQuota(url, wsStore, env, fetchImpl) {
  const force = url?.searchParams?.get('force') === '1';
  const { publicStatus } = await getDriveConfigSafe(wsStore, env);
  const cachedQuota = publicStatus.storageQuota;
  if (!force && cachedQuota?.limitBytes > 0 && cachedQuota.fetchedAt) {
    const ageMs = Date.now() - new Date(cachedQuota.fetchedAt).getTime();
    if (Number.isFinite(ageMs) && ageMs >= 0 && ageMs < 5 * 60 * 1000) {
      return jsonResponse({
        ok: true,
        cached: true,
        storageQuota: cachedQuota,
        driveStatus: publicStatus
      }, 200);
    }
  }

  const gasRes = await callGasBridge(wsStore, env, 'get_storage_quota', {}, fetchImpl, { timeoutMs: 14000 });
  const { publicStatus: afterStatus } = await getDriveConfigSafe(wsStore, env);
  if (!gasRes.ok) {
    const errMsg = String(gasRes.error || '');
    const needGasUpdate = /tidak dikenali|unknown action/i.test(errMsg);
    return jsonResponse({
      ok: false,
      unconfigured: Boolean(gasRes.unconfigured),
      needGasUpdate,
      error: needGasUpdate
        ? 'Script Google Drive (code.gs) belum memiliki handler get_storage_quota. Perbarui code.gs di script.google.com lalu Deploy Versi Baru agar kuota asli Google Drive terbaca otomatis.'
        : (errMsg || 'Gagal memeriksa kuota Google Drive.'),
      storageQuota: afterStatus.storageQuota || null,
      driveStatus: afterStatus
    }, 200);
  }

  const finalQuota = afterStatus.storageQuota || gasRes.data?.storageQuota || null;
  return jsonResponse({
    ok: Boolean(finalQuota?.limitBytes > 0),
    cached: false,
    storageQuota: finalQuota,
    driveStatus: afterStatus,
    ...(finalQuota?.limitBytes > 0 ? {} : { error: 'Google Apps Script belum mengembalikan batas kapasitas akun Drive.' })
  }, 200);
}

/**
 * Menyimpan daftar definisi folder kustom Gudang File & Dokumen (nama, kelompok jenis, kategori, deskripsi, link Drive).
 */
async function handleSaveGeneralDocFolders(user, unitId, body, wsStore) {
  const rawList = Array.isArray(body?.folders) ? body.folders : [];
  const seen = new Set();
  const cleanFolders = [];
  for (const item of rawList) {
    if (!item || typeof item !== 'object') continue;
    const cleanName = sanitizeDriveCompatibleFolderName(item.name || item.nama || '', '');
    if (!cleanName) continue;
    const key = cleanName.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    cleanFolders.push({
      id: String(item.id || `fld-${key.replace(/[^a-z0-9]+/g, '-')}`).slice(0, 64),
      name: cleanName,
      group: ['documents', 'images', 'media', 'archives'].includes(item.group) ? item.group : 'documents',
      kategori: String(item.kategori || 'Umum / Lainnya').trim().slice(0, 80),
      description: String(item.description || '').trim().slice(0, 240),
      color: String(item.color || '').trim().slice(0, 32),
      driveFolderUrl: String(item.driveFolderUrl || '').trim().slice(0, 240),
      createdAt: String(item.createdAt || new Date().toISOString()),
      updatedBy: user.username
    });
  }
  cleanFolders.sort((a, b) => a.name.localeCompare(b.name, 'id'));
  await setUnitBlob(wsStore, unitId, BLOB_KEYS.GENERAL_DOC_FOLDERS, cleanFolders);
  const syncMeta = await bumpSyncMeta(wsStore, 'general_doc_folders_saved', null, unitId);
  return jsonResponse({
    ok: true,
    unitId,
    generalDocFolders: cleanFolders,
    syncRev: syncMeta.rev
  }, 200);
}

/**
 * Ruang Kerja Pribadi & Riwayat Chat AI Privat per Akun (terisolasi dari pengguna lain).
 */
async function handleGetPrivateWorkspace(user, unitId, wsStore) {
  const privateWorkspace = await getPrivateWorkspace(wsStore, unitId, user.id);
  return jsonResponse({
    ok: true,
    unitId,
    ownerUserId: user.id,
    privateWorkspace: privateWorkspace || null
  }, 200);
}

async function handleSavePrivateWorkspace(user, unitId, body, wsStore) {
  let payload = (body.privateWorkspace && typeof body.privateWorkspace === 'object')
    ? body.privateWorkspace
    : null;
  if (!payload && (body.privateWorkspaceUploadId || body.compressedPrivateWorkspaceGzipB64)) {
    try {
      const decoded = await decodeBase64JsonPayload(unitId, {
        uploadId: body.privateWorkspaceUploadId,
        totalChunks: body.privateWorkspaceTotalChunks,
        encoding: body.privateWorkspaceEncoding || 'gzip_b64',
        gzipB64: body.compressedPrivateWorkspaceGzipB64
      }, wsStore);
      if (decoded && typeof decoded === 'object') {
        payload = decoded;
      }
    } catch (err) {
      return jsonResponse({ ok: false, error: err?.message || 'Gagal membaca payload ruang kerja terkompresi.' }, 400);
    }
  }
  if (!payload) payload = body;
  const saved = await savePrivateWorkspace(wsStore, unitId, user.id, payload);
  return jsonResponse({
    ok: true,
    unitId,
    ownerUserId: user.id,
    updatedAt: saved?.updatedAt || new Date().toISOString()
  }, 200);
}

async function handleExportCloudBackup(user, wsStore) {
  if (user.role !== 'admin') {
    return jsonResponse({ ok: false, error: 'Hanya Administrator yang dapat mengunduh cadangan penuh sistem.' }, 403);
  }
  const users = (await wsStore.get(BLOB_KEYS.USERS, { type: 'json' })) || [];
  const driveConfig = await wsStore.get(BLOB_KEYS.DRIVE_CONFIG, { type: 'json' });
  const simdikConfig = await wsStore.get(BLOB_KEYS.SIMDIK_CONFIG, { type: 'json' });
  const globalApiVault = await wsStore.get(BLOB_KEYS.API_VAULT, { type: 'json' });

  const units = {};
  let totalVault = 0;
  let totalOutgoing = 0;
  let totalIncoming = 0;
  let totalExternalBytes = 0;
  const MAX_INCOMING_BIN_BYTES = 18_000_000;

  for (const uId of ['smk', 'smp']) {
    const [
      permissions,
      schoolProfile,
      kopGallery,
      apiVault,
      agendaBook,
      docDrafts,
      letterVaultRaw,
      outgoingListRaw,
      incomingListRaw,
      generalDocsListRaw,
      generalDocFoldersRaw,
      studentCasesListRaw,
      syncMeta
    ] = await Promise.all([
      getUnitBlob(wsStore, uId, BLOB_KEYS.PERMISSIONS, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.KOP_GALLERY, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.API_VAULT, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.AGENDA_BOOK, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.DOC_DRAFTS, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.LETTER_VAULT, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.OUTGOING_LIST, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.INCOMING_LIST, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.GENERAL_DOCS_LIST, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.GENERAL_DOC_FOLDERS, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.STUDENT_CASES, { type: 'json' }),
      getUnitBlob(wsStore, uId, BLOB_KEYS.SYNC_META, { type: 'json' })
    ]);

    const letterVault = Array.isArray(letterVaultRaw) ? letterVaultRaw : [];
    const outgoingList = Array.isArray(outgoingListRaw) ? outgoingListRaw : [];
    const incomingList = Array.isArray(incomingListRaw) ? incomingListRaw : [];
    const generalDocsList = Array.isArray(generalDocsListRaw) ? generalDocsListRaw : [];
    const generalDocFoldersList = Array.isArray(generalDocFoldersRaw) ? generalDocFoldersRaw : [];
    const studentCasesList = Array.isArray(studentCasesListRaw) ? studentCasesListRaw : [];
    totalVault += letterVault.length;
    totalOutgoing += outgoingList.length;
    totalIncoming += incomingList.length;

    const vaultDetails = {};
    for (const v of letterVault) {
      if (!v?.id) continue;
      const ext = await getUnitBlob(wsStore, uId, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${v.id}`, { type: 'json' });
      if (ext && typeof ext === 'object') vaultDetails[v.id] = ext;
    }

    const outgoingSnapshots = {};
    const outgoingPdfs = {};
    for (const o of outgoingList) {
      if (!o?.id) continue;
      const snap = await getUnitBlob(wsStore, uId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${o.id}`, { type: 'json' });
      if (snap && typeof snap === 'object') outgoingSnapshots[o.id] = snap;
      if (o.hasArchivedPdf && totalExternalBytes < MAX_INCOMING_BIN_BYTES) {
        const pdfRec = await getUnitBlob(wsStore, uId, `${BLOB_KEYS.OUTGOING_PDF_PREFIX}${o.id}`, { type: 'json' });
        if (pdfRec && typeof pdfRec === 'object') {
          const approxPdf = JSON.stringify(pdfRec).length;
          if (totalExternalBytes + approxPdf <= MAX_INCOMING_BIN_BYTES) {
            outgoingPdfs[o.id] = pdfRec;
            totalExternalBytes += approxPdf;
          }
        }
      }
    }

    const incomingFiles = {};
    for (const inc of incomingList) {
      if (!inc?.id || totalExternalBytes >= MAX_INCOMING_BIN_BYTES) continue;
      const fBlob = await getUnitBlob(wsStore, uId, `${BLOB_KEYS.INCOMING_FILE_PREFIX}${inc.id}`, { type: 'json' });
      if (fBlob && typeof fBlob === 'object') {
        const approx = JSON.stringify(fBlob).length;
        if (totalExternalBytes + approx <= MAX_INCOMING_BIN_BYTES) {
          incomingFiles[inc.id] = fBlob;
          totalExternalBytes += approx;
        }
      }
    }

    const privateWorkspaces = {};
    for (const usr of Array.isArray(users) ? users : []) {
      if (!usr?.id) continue;
      const priv = await getPrivateWorkspace(wsStore, uId, usr.id);
      if (priv && typeof priv === 'object') {
        privateWorkspaces[usr.id] = priv;
      }
    }

    units[uId] = {
      permissions: permissions || null,
      schoolProfile: schoolProfile || null,
      kopGallery: Array.isArray(kopGallery) ? kopGallery : null,
      apiVault: apiVault || null,
      agendaBook: agendaBook || null,
      docDrafts: docDrafts || null,
      letterVault,
      vaultDetails,
      outgoingList,
      outgoingSnapshots,
      outgoingPdfs,
      incomingList,
      incomingFiles,
      generalDocsList,
      generalDocFoldersList,
      studentCasesList,
      privateWorkspaces,
      syncMeta: syncMeta || null
    };
  }

  const exportedAt = new Date().toISOString();
  const bodyCore = {
    format: 'alhawari-cloud-backup-v1',
    exportedAt,
    global: {
      users: Array.isArray(users) ? users : [],
      driveConfig: driveConfig || null,
      simdikConfig: simdikConfig || null,
      apiVault: globalApiVault || null
    },
    units
  };
  const checksumSha256 = sha256Hex(JSON.stringify(bodyCore));
  const fullPayload = {
    ...bodyCore,
    exportedBy: user.username,
    checksumSha256
  };

  const gzBuf = zlib.gzipSync(Buffer.from(JSON.stringify(fullPayload), 'utf8'));
  const compressedBackupGzipB64 = gzBuf.toString('base64');

  return jsonResponse({
    ok: true,
    format: fullPayload.format,
    exportedAt,
    checksumSha256,
    compressedBackupGzipB64,
    stats: {
      users: Array.isArray(users) ? users.length : 0,
      vaultCount: totalVault,
      outgoingCount: totalOutgoing,
      incomingCount: totalIncoming,
      gzipKb: Math.max(1, Math.round(gzBuf.length / 1024))
    }
  }, 200);
}

async function handleRestoreCloudBackup(user, unitId, body, wsStore) {
  if (user.role !== 'admin') {
    return jsonResponse({ ok: false, error: 'Hanya Administrator yang dapat memulihkan cadangan sistem.' }, 403);
  }

  let backup = (body.backup && typeof body.backup === 'object') ? body.backup : null;
  if (!backup && (body.backupUploadId || body.compressedBackupGzipB64)) {
    try {
      const decoded = await decodeBase64JsonPayload(unitId, {
        uploadId: body.backupUploadId,
        totalChunks: body.backupTotalChunks,
        encoding: body.backupEncoding || 'gzip_b64',
        gzipB64: body.compressedBackupGzipB64
      }, wsStore);
      if (decoded && typeof decoded === 'object') backup = decoded;
    } catch (err) {
      return jsonResponse({ ok: false, error: err?.message || 'Gagal membaca berkas cadangan terkompresi.' }, 400);
    }
  }

  if (!backup || backup.format !== 'alhawari-cloud-backup-v1' || !backup.units || typeof backup.units !== 'object') {
    return jsonResponse({ ok: false, error: 'Format berkas cadangan tidak valid (bukan alhawari-cloud-backup-v1).' }, 400);
  }

  if (backup.checksumSha256) {
    const verifyCore = {
      format: backup.format,
      exportedAt: backup.exportedAt,
      global: backup.global,
      units: backup.units
    };
    const expectedHash = sha256Hex(JSON.stringify(verifyCore));
    if (expectedHash !== backup.checksumSha256) {
      return jsonResponse({ ok: false, error: 'Checksum cadangan tidak cocok (file kemungkinan rusak atau dimodifikasi).' }, 400);
    }
  }

  const g = backup.global || {};
  if (Array.isArray(g.users) && g.users.length > 0) {
    await wsStore.setJSON(BLOB_KEYS.USERS, g.users);
  }
  if (g.driveConfig && typeof g.driveConfig === 'object') {
    await wsStore.setJSON(BLOB_KEYS.DRIVE_CONFIG, g.driveConfig);
  }
  if (g.simdikConfig && typeof g.simdikConfig === 'object') {
    await wsStore.setJSON(BLOB_KEYS.SIMDIK_CONFIG, g.simdikConfig);
  }
  const restoredGlobalApiVault = g.apiVault || backup.units?.smk?.apiVault || backup.units?.smp?.apiVault || null;
  if (restoredGlobalApiVault) {
    await wsStore.setJSON(BLOB_KEYS.API_VAULT, restoredGlobalApiVault);
  }

  const stats = { unitsRestored: 0, vaultCount: 0, outgoingCount: 0, incomingCount: 0 };
  for (const uId of ['smk', 'smp']) {
    const unitData = backup.units[uId];
    if (!unitData || typeof unitData !== 'object') continue;
    stats.unitsRestored += 1;

    if (unitData.permissions) await setUnitBlob(wsStore, uId, BLOB_KEYS.PERMISSIONS, unitData.permissions);
    if (unitData.schoolProfile) await setUnitBlob(wsStore, uId, BLOB_KEYS.SCHOOL_PROFILE, unitData.schoolProfile);
    if (Array.isArray(unitData.kopGallery)) await setUnitBlob(wsStore, uId, BLOB_KEYS.KOP_GALLERY, unitData.kopGallery);
    if (unitData.apiVault) await setUnitBlob(wsStore, uId, BLOB_KEYS.API_VAULT, unitData.apiVault);
    if (unitData.agendaBook) await setUnitBlob(wsStore, uId, BLOB_KEYS.AGENDA_BOOK, unitData.agendaBook);
    if (unitData.docDrafts) await setUnitBlob(wsStore, uId, BLOB_KEYS.DOC_DRAFTS, unitData.docDrafts);

    if (Array.isArray(unitData.letterVault)) {
      await setUnitBlob(wsStore, uId, BLOB_KEYS.LETTER_VAULT, unitData.letterVault);
      stats.vaultCount += unitData.letterVault.length;
    }
    if (unitData.vaultDetails && typeof unitData.vaultDetails === 'object') {
      for (const [id, detailObj] of Object.entries(unitData.vaultDetails)) {
        if (detailObj) await setUnitBlob(wsStore, uId, `${BLOB_KEYS.VAULT_DETAIL_PREFIX}${id}`, detailObj);
      }
    }

    if (Array.isArray(unitData.outgoingList)) {
      await setUnitBlob(wsStore, uId, BLOB_KEYS.OUTGOING_LIST, unitData.outgoingList);
      stats.outgoingCount += unitData.outgoingList.length;
    }
    if (unitData.outgoingSnapshots && typeof unitData.outgoingSnapshots === 'object') {
      for (const [id, snapObj] of Object.entries(unitData.outgoingSnapshots)) {
        if (snapObj) await setUnitBlob(wsStore, uId, `${BLOB_KEYS.OUTGOING_SNAPSHOT_PREFIX}${id}`, snapObj);
      }
    }
    if (unitData.outgoingPdfs && typeof unitData.outgoingPdfs === 'object') {
      for (const [id, pdfObj] of Object.entries(unitData.outgoingPdfs)) {
        if (pdfObj) await setUnitBlob(wsStore, uId, `${BLOB_KEYS.OUTGOING_PDF_PREFIX}${id}`, pdfObj);
      }
    }

    if (Array.isArray(unitData.incomingList)) {
      await setUnitBlob(wsStore, uId, BLOB_KEYS.INCOMING_LIST, unitData.incomingList);
      stats.incomingCount += unitData.incomingList.length;
    }
    if (Array.isArray(unitData.generalDocsList)) {
      await setUnitBlob(wsStore, uId, BLOB_KEYS.GENERAL_DOCS_LIST, unitData.generalDocsList);
    }
    if (Array.isArray(unitData.generalDocFoldersList)) {
      await setUnitBlob(wsStore, uId, BLOB_KEYS.GENERAL_DOC_FOLDERS, unitData.generalDocFoldersList);
    }
    if (Array.isArray(unitData.studentCasesList)) {
      await setUnitBlob(wsStore, uId, BLOB_KEYS.STUDENT_CASES, unitData.studentCasesList);
    }
    if (unitData.incomingFiles && typeof unitData.incomingFiles === 'object') {
      for (const [id, fileObj] of Object.entries(unitData.incomingFiles)) {
        if (fileObj) await setUnitBlob(wsStore, uId, `${BLOB_KEYS.INCOMING_FILE_PREFIX}${id}`, fileObj);
      }
    }

    if (unitData.privateWorkspaces && typeof unitData.privateWorkspaces === 'object') {
      for (const [usrId, privObj] of Object.entries(unitData.privateWorkspaces)) {
        if (usrId && privObj) await savePrivateWorkspace(wsStore, uId, usrId, privObj);
      }
    }

    await bumpSyncMeta(wsStore, `restore:${user.username}`, Array.isArray(unitData.outgoingList) ? unitData.outgoingList : null, uId);
  }

  return jsonResponse({
    ok: true,
    restoredAt: new Date().toISOString(),
    stats
  }, 200);
}

async function handleSimdikStudents(url, wsStore, env, fetchImpl) {
  const query = Object.fromEntries(url.searchParams.entries());
  const res = await fetchSimdikStudents(wsStore, env, query, fetchImpl);
  if (!res.ok) {
    return jsonResponse({ ok: false, error: res.error || 'Gagal memuat data siswa dari SIMDIK.' }, res.status || 502);
  }
  return jsonResponse(res, 200);
}

async function handleSimdikTeachers(url, wsStore, env, fetchImpl) {
  const query = Object.fromEntries(url.searchParams.entries());
  const res = await fetchSimdikTeachers(wsStore, env, query, fetchImpl);
  if (!res.ok) {
    return jsonResponse({ ok: false, error: res.error || 'Gagal memuat data guru dari SIMDIK.' }, res.status || 502);
  }
  return jsonResponse(res, 200);
}

async function handleSimdikRombels(url, wsStore, env, fetchImpl) {
  const query = Object.fromEntries(url.searchParams.entries());
  const res = await fetchSimdikRombels(wsStore, env, query, fetchImpl);
  if (!res.ok) {
    return jsonResponse({ ok: false, error: res.error || 'Gagal memuat data rombel dari SIMDIK.' }, res.status || 502);
  }
  return jsonResponse(res, 200);
}

async function handleConfigureSimdik(user, body, wsStore, env, fetchImpl) {
  if (user.role !== 'admin') {
    return jsonResponse({ ok: false, error: 'Hanya Administrator yang dapat mengatur konfigurasi API Core SIMDIK.' }, 403);
  }

  const nextPatch = {};
  if (body.baseUrl !== undefined) {
    const cleanUrl = String(body.baseUrl || '').trim().replace(/\/+$/, '');
    if (cleanUrl) nextPatch.baseUrl = cleanUrl;
  }
  if (body.apiKey !== undefined && String(body.apiKey).trim() !== '') {
    nextPatch.apiKey = String(body.apiKey).trim();
  }
  if (body.ssoEnabled !== undefined) {
    nextPatch.ssoEnabled = Boolean(body.ssoEnabled);
  }

  const probe = await testAndSummarySimdikConnection(wsStore, env, {
    overrideBaseUrl: nextPatch.baseUrl || '',
    overrideApiKey: nextPatch.apiKey || '',
    fetchImpl
  });

  if (!probe.ok) {
    await saveSimdikStatusUpdate(wsStore, { ...nextPatch, lastError: probe.error });
    const { publicStatus } = await getSimdikConfigSafe(wsStore, env);
    return jsonResponse({ ok: false, error: probe.error, simdikStatus: publicStatus }, probe.status || 502);
  }

  const nowIso = new Date().toISOString();
  await saveSimdikStatusUpdate(wsStore, {
    ...nextPatch,
    counts: probe.counts,
    lastSyncAt: nowIso,
    lastError: ''
  });
  const { publicStatus } = await getSimdikConfigSafe(wsStore, env);
  return jsonResponse({
    ok: true,
    counts: probe.counts,
    simdikStatus: publicStatus
  }, 200);
}

async function handleSyncSimdikDirectory(user, unitId, wsStore, env, fetchImpl) {
  const probe = await testAndSummarySimdikConnection(wsStore, env, { fetchImpl });
  if (!probe.ok) {
    await saveSimdikStatusUpdate(wsStore, { lastError: probe.error });
    const { publicStatus } = await getSimdikConfigSafe(wsStore, env);
    return jsonResponse({ ok: false, error: probe.error, simdikStatus: publicStatus }, probe.status || 502);
  }

  const teachersRes = await fetchSimdikTeachers(wsStore, env, { limit: 200 }, fetchImpl);
  const simdikStaff = teachersRes.ok ? (teachersRes.staffDirectory || []) : [];

  const defaults = getUnitDefaultsSnapshot(unitId);
  const existingProfile = (await getUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' })) || defaults.schoolProfile;
  const mergedStaff = mergeStaffDirectoryWithDefaults(simdikStaff, existingProfile.staffDirectory || undefined);

  // Perbarui NIP Kepala Sekolah SMK/SMP jika masih kosong/'-' dan ditemukan di SIMDIK
  const smkKepsek = (probe.teachers || []).find(t => t.simdikRole === 'KEPSEK' && t.unitHint === 'smk' && t.nip);
  const smpKepsek = (probe.teachers || []).find(t => t.simdikRole === 'KEPSEK' && t.unitHint === 'smp' && t.nip);

  const nextProfile = {
    ...existingProfile,
    staffDirectory: mergedStaff,
    staffDirectoryCustomized: true,
    ...(unitId === 'smk' && smkKepsek && (!existingProfile.principalNip || existingProfile.principalNip === '-')
      ? { principalNip: smkKepsek.nip }
      : {}),
    ...(unitId === 'smp' && smpKepsek && (!existingProfile.principalNip || existingProfile.principalNip === '-')
      ? { principalNip: smpKepsek.nip }
      : {})
  };
  if (nextProfile.smpProfile && smpKepsek && (!nextProfile.smpProfile.principalNip || nextProfile.smpProfile.principalNip === '-')) {
    nextProfile.smpProfile = { ...nextProfile.smpProfile, principalNip: smpKepsek.nip };
  }

  await setUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, nextProfile);
  await wsStore.setJSON(BLOB_KEYS.SIMDIK_CACHE, {
    rombels: probe.rombels || [],
    counts: probe.counts,
    syncedAt: new Date().toISOString()
  });
  await saveSimdikStatusUpdate(wsStore, {
    counts: probe.counts,
    lastSyncAt: new Date().toISOString(),
    lastError: ''
  });
  const syncMeta = await bumpSyncMeta(wsStore, 'simdik_directory_synced', null, unitId);
  const { publicStatus } = await getSimdikConfigSafe(wsStore, env);

  return jsonResponse({
    ok: true,
    unitId,
    counts: probe.counts,
    staffDirectory: mergedStaff,
    rombels: probe.rombels || [],
    schoolProfile: nextProfile,
    simdikStatus: publicStatus,
    syncRev: syncMeta.rev
  }, 200);
}

/**
 * Router utama yang diekspor untuk runtime Netlify dan dapat diuji langsung di Node.js unit test.
 */
export async function handleWorkspaceRequest(req, options = {}) {
  const wsStore = (options.workspaceStoreFactory || defaultWorkspaceStoreFactory)();
  const verifyStore = (options.verificationStoreFactory || defaultVerificationStoreFactory)();
  const env = options.env || null;
  const fetchImpl = options.fetchImpl || globalThis.fetch;

  const url = new URL(req.url);
  const method = (req.method || 'GET').toUpperCase();
  const action = (
    options.context?.params?.action ||
    url.searchParams.get('action') ||
    ''
  ).trim();

  if (method === 'GET' && action === 'health') {
    const [{ publicStatus }, { publicStatus: simdikPublic }] = await Promise.all([
      getDriveConfigSafe(wsStore, env),
      getSimdikConfigSafe(wsStore, env)
    ]);
    const wantProbe = url.searchParams.get('probe') === 'simdik';
    const simdikProbe = wantProbe ? await probeSimdikRaw(wsStore, env, fetchImpl) : undefined;
    return jsonResponse({
      ok: true,
      service: 'workspace',
      driveConfigured: publicStatus.configured,
      simdikConfigured: simdikPublic.configured,
      ...(simdikProbe ? { simdikProbe } : {})
    }, 200);
  }

  if (method === 'POST' && action === 'login') {
    let body = {};
    try { body = await req.json(); } catch { return jsonResponse({ ok: false, error: 'Payload JSON login tidak valid.' }, 400); }
    return handleLogin(body, wsStore, env, fetchImpl, req);
  }

  const user = await authenticateRequest(req, wsStore, env);
  if (!user) {
    return jsonResponse({ ok: false, error: 'Sesi login tidak valid atau telah berakhir. Silakan masuk kembali.' }, 401);
  }

  if (method === 'GET') {
    const unitCheck = resolveRequestUnit(user, url.searchParams.get('unit') || url.searchParams.get('unitId') || '');
    if (!unitCheck.ok) {
      return jsonResponse({ ok: false, error: unitCheck.error }, unitCheck.status || 403);
    }
    const unitId = unitCheck.unitId;

    if (action === 'session') {
      const [permissions, { publicStatus }, { publicStatus: simdikStatus }] = await Promise.all([
        getEffectivePermissions(wsStore, unitId),
        getDriveConfigSafe(wsStore, env),
        getSimdikConfigSafe(wsStore, env)
      ]);
      return jsonResponse({
        ok: true,
        unitId,
        availableUnits: normalizeUserUnitScope(user.unitId, user.role) === 'all' ? ['smk', 'smp'] : [unitId],
        user: sanitizePublicUser(user),
        permissions,
        driveStatus: publicStatus,
        simdikStatus
      }, 200);
    }
    if (action === 'bootstrap') {
      const explicitUnitParam = url.searchParams.get('unit') || url.searchParams.get('unitId') || '';
      return handleBootstrap(user, unitId, wsStore, env, { explicitUnit: explicitUnitParam });
    }
    if (action === 'poll_updates') {
      return handlePollUpdates(user, unitId, url, wsStore, env);
    }
    if (action === 'get_private_workspace') {
      return handleGetPrivateWorkspace(user, unitId, wsStore);
    }
    if (action === 'get_incoming_file') {
      return handleGetIncomingFile(user, unitId, url, wsStore);
    }
    if (action === 'get_general_doc_file') {
      return handleGetGeneralDocFile(user, unitId, url, wsStore);
    }
    if (action === 'get_outgoing_detail') {
      return handleGetOutgoingDetail(user, unitId, url, wsStore);
    }
    if (action === 'get_vault_detail') {
      return handleGetVaultDetail(user, unitId, url, wsStore);
    }
    if (action === 'export_backup') {
      return handleExportCloudBackup(user, wsStore);
    }
    if (action === 'simdik_students') {
      return handleSimdikStudents(url, wsStore, env, fetchImpl);
    }
    if (action === 'simdik_teachers') {
      return handleSimdikTeachers(url, wsStore, env, fetchImpl);
    }
    if (action === 'simdik_rombels') {
      return handleSimdikRombels(url, wsStore, env, fetchImpl);
    }
    if (action === 'drive_storage_quota') {
      return handleGetDriveStorageQuota(url, wsStore, env, fetchImpl);
    }
    return jsonResponse({ ok: false, error: `Aksi GET tidak dikenali: ${action}` }, 400);
  }

  if (method === 'POST') {
    let body = {};
    try { body = await req.json(); } catch { return jsonResponse({ ok: false, error: 'Payload JSON tidak valid.' }, 400); }

    const requestedUnit = url.searchParams.get('unit') || body.activeUnitId || body.unit || (action === 'manage_users' ? '' : body.unitId) || '';
    const unitCheck = resolveRequestUnit(user, requestedUnit);
    if (!unitCheck.ok) {
      return jsonResponse({ ok: false, error: unitCheck.error }, unitCheck.status || 403);
    }
    const unitId = unitCheck.unitId;

    const WALAS_ALLOWED_POST_ACTIONS = new Set([
      'save_student_case',
      'delete_student_case',
      'save_private_workspace',
      'change_password',
      'request_acc',
      'upload_incoming_chunk',
      'record_outgoing'
    ]);
    if (user.role === 'walas') {
      if (!WALAS_ALLOWED_POST_ACTIONS.has(action) || (action === 'record_outgoing' && Boolean(body.authorizeSah))) {
        return jsonResponse({
          ok: false,
          error: 'Akun Wali Kelas khusus untuk Pencatatan Kasus Siswa, Laporan Bulanan, & Pengajuan ACC Kepala Sekolah.'
        }, 403);
      }
    }

    switch (action) {
      case 'save_state':
        return handleSaveState(user, unitId, body, wsStore, env, fetchImpl);
      case 'save_private_workspace':
        return handleSavePrivateWorkspace(user, unitId, body, wsStore);
      case 'restore_backup':
        return handleRestoreCloudBackup(user, unitId, body, wsStore);
      case 'migrate_local':
        return handleMigrateLocal(user, unitId, body, wsStore);
      case 'record_outgoing':
        return handleRecordOutgoing(user, unitId, body, wsStore, verifyStore, env, fetchImpl);
      case 'authorize_outgoing':
        return handleAuthorizeOutgoing(user, unitId, body, wsStore, verifyStore, env, fetchImpl);
      case 'request_acc':
        return handleRequestAcc(user, unitId, body, wsStore, env, fetchImpl);
      case 'approve_acc':
        return handleApproveAcc(user, unitId, body, wsStore, verifyStore, env, fetchImpl);
      case 'reject_acc':
        return handleRejectAcc(user, unitId, body, wsStore, env, fetchImpl);
      case 'cancel_acc':
        return handleCancelAcc(user, unitId, body, wsStore);
      case 'revoke_outgoing':
        return handleRevokeOutgoing(user, unitId, body, wsStore, verifyStore, env, fetchImpl);
      case 'update_outgoing_qr':
        return handleUpdateOutgoingQr(user, unitId, body, wsStore);
      case 'update_outgoing_from_editor':
        return handleUpdateOutgoingFromEditor(user, unitId, body, wsStore, verifyStore, env, fetchImpl);
      case 'replace_outgoing_qr':
        return handleReplaceOutgoingQr(user, unitId, body, wsStore, verifyStore, env, fetchImpl);
      case 'save_outgoing_pdf':
        return handleSaveOutgoingPdf(user, unitId, body, wsStore, env, fetchImpl);
      case 'delete_outgoing':
        return handleDeleteOutgoing(user, unitId, body, wsStore, verifyStore);
      case 'update_permissions':
        return handleUpdatePermissions(user, unitId, body, wsStore);
      case 'manage_users':
        return handleManageUsers(user, body, wsStore, env);
      case 'change_password':
        return handleChangeOwnPassword(user, body, wsStore, env);
      case 'configure_drive':
        return handleConfigureDrive(user, body, wsStore, env, fetchImpl);
      case 'sync_drive':
        return handleSyncDrive(user, unitId, body, wsStore, env, fetchImpl);
      case 'configure_simdik':
        return handleConfigureSimdik(user, body, wsStore, env, fetchImpl);
      case 'sync_simdik_directory':
        return handleSyncSimdikDirectory(user, unitId, wsStore, env, fetchImpl);
      case 'upload_incoming_chunk':
        return handleUploadIncomingChunk(user, unitId, body, wsStore);
      case 'record_incoming':
        return handleRecordIncoming(user, unitId, body, wsStore, env, fetchImpl);
      case 'sync_incoming_drive':
        return handleSyncIncomingDrive(user, unitId, body, wsStore, env, fetchImpl);
      case 'delete_incoming':
        return handleDeleteIncoming(user, unitId, body, wsStore, env, fetchImpl);
      case 'record_general_doc':
        return handleRecordGeneralDoc(user, unitId, body, wsStore, env, fetchImpl);
      case 'update_general_doc':
        return handleUpdateGeneralDoc(user, unitId, body, wsStore);
      case 'sync_general_doc_drive':
        return handleSyncGeneralDocDrive(user, unitId, body, wsStore, env, fetchImpl);
      case 'delete_general_doc':
        return handleDeleteGeneralDoc(user, unitId, body, wsStore, env, fetchImpl);
      case 'save_general_doc_folders':
        return handleSaveGeneralDocFolders(user, unitId, body, wsStore);
      case 'save_student_case':
        return handleSaveStudentCase(user, unitId, body, wsStore);
      case 'delete_student_case':
        return handleDeleteStudentCase(user, unitId, body, wsStore);
      default:
        return jsonResponse({ ok: false, error: `Aksi POST tidak dikenali: ${action}` }, 400);
    }
  }

  return jsonResponse({ ok: false, error: `Metode ${method} tidak didukung.` }, 405);
}

export default async function handler(req, context) {
  try {
    return await handleWorkspaceRequest(req, { context });
  } catch (err) {
    console.error('[workspace] Error:', err);
    return jsonResponse({ ok: false, error: `Gangguan server workspace: ${err?.message || 'internal error'}` }, 500);
  }
}
