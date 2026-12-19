/**
 * netlify/functions/_lib/workspaceStore.mjs
 * Layanan Backend Terpusat untuk Autentikasi RBAC (Admin / Kepsek / TU),
 * Delegasi Pengesahan Legal Kepala Sekolah -> TU, Sinkronisasi Workspace Multi-Perangkat
 * (Surat Keluar, Gudang Surat, Profil/Kop, Gudang API tak terbatas), & Jembatan Google Drive.
 */

import crypto from 'node:crypto';
import { getStore } from '@netlify/blobs';
import { getDefaultSchoolProfileForUnit, normalizeUnitId, VALID_UNIT_IDS } from '../../../js/letters/schoolProfile.js';
import { getDefaultKopGalleryForUnit } from '../../../js/letters/defaultKop.js';

export const WORKSPACE_STORE_NAME = 'school-workspace';
export const VERIFICATION_STORE_NAME = 'letter-verifications';

export const BLOB_KEYS = Object.freeze({
  USERS: 'auth_users',
  USERS_SMP_SEEDED: 'auth_users_smp_seeded_v1',
  PERMISSIONS: 'auth_permissions',
  DRIVE_CONFIG: 'drive_config',
  SIMDIK_CONFIG: 'simdik_config',
  SIMDIK_CACHE: 'simdik_cache_v1',
  SERVER_SECRET: 'server_hmac_secret',
  SCHOOL_PROFILE: 'data_school_profile',
  KOP_GALLERY: 'data_kop_gallery',
  LETTER_VAULT: 'data_letter_vault',
  VAULT_DETAIL_PREFIX: 'vault_detail_',
  API_VAULT: 'data_api_vault',
  AGENDA_BOOK: 'data_agenda_book',
  OUTGOING_LIST: 'data_outgoing_list',
  OUTGOING_SNAPSHOT_PREFIX: 'out_snap_',
  OUTGOING_PDF_PREFIX: 'out_pdf_',
  INCOMING_LIST: 'data_incoming_list',
  INCOMING_FILE_PREFIX: 'incoming_file_',
  GENERAL_DOCS_LIST: 'data_general_docs_list',
  GENERAL_DOC_FILE_PREFIX: 'general_doc_file_',
  GENERAL_DOC_FOLDERS: 'data_general_doc_folders',
  STUDENT_CASES: 'data_student_cases',
  DOC_DRAFTS: 'data_doc_drafts',
  SYNC_META: 'sync_meta'
});

export function normalizeUserUnitScope(unitVal = '', role = '') {
  const raw = String(unitVal || '').trim().toLowerCase();
  if (raw === 'all' || raw === 'yayasan') return 'all';
  if (raw === 'smp') return 'smp';
  if (raw === 'smk') return 'smk';
  return role === 'admin' ? 'all' : 'smk';
}

export function unitBlobKey(unitId = 'smk', baseKey = '') {
  const unit = normalizeUnitId(unitId);
  return `u_${unit}__${baseKey}`;
}

export async function getUnitBlob(wsStore, unitId = 'smk', baseKey = '', opts = { type: 'json' }) {
  const unit = normalizeUnitId(unitId);
  const scoped = await wsStore.get(unitBlobKey(unit, baseKey), opts);
  if (scoped !== null && scoped !== undefined) return scoped;
  // Kompatibilitas mundur data lama SMK sebelum multi-unit (SMP tetap 100% terisolasi)
  if (unit === 'smk') {
    return wsStore.get(baseKey, opts);
  }
  return null;
}

export async function setUnitBlob(wsStore, unitId = 'smk', baseKey = '', value) {
  return wsStore.setJSON(unitBlobKey(unitId, baseKey), value);
}

export async function deleteUnitBlob(wsStore, unitId = 'smk', baseKey = '') {
  if (typeof wsStore.delete !== 'function') return;
  const unit = normalizeUnitId(unitId);
  try { await wsStore.delete(unitBlobKey(unit, baseKey)); } catch {}
  if (unit === 'smk') {
    try { await wsStore.delete(baseKey); } catch {}
  }
}

export function privateWorkspaceBlobKey(unitId = 'smk', userId = '') {
  const unit = normalizeUnitId(unitId);
  const safeUid = String(userId || '').replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 80);
  return `priv_u_${unit}__${safeUid}__ws`;
}

export function stripRedundantSchoolMediaFromProfile(sp = null) {
  if (!sp || typeof sp !== 'object') return sp;
  const out = { ...sp };
  if (typeof out.kopImage === 'string' && out.kopImage.length > 512) out.kopImage = '';
  if (typeof out.logo === 'string' && out.logo.length > 512) out.logo = '';
  if (typeof out.principalSignatureImage === 'string' && out.principalSignatureImage.length > 512) out.principalSignatureImage = '';
  if (typeof out.adminFinanceSignatureImage === 'string' && out.adminFinanceSignatureImage.length > 512) out.adminFinanceSignatureImage = '';
  if (typeof out.smpPrincipalSignatureImage === 'string' && out.smpPrincipalSignatureImage.length > 512) out.smpPrincipalSignatureImage = '';
  if (out.smpProfile && typeof out.smpProfile === 'object') {
    out.smpProfile = stripRedundantSchoolMediaFromProfile(out.smpProfile);
  }
  if (Array.isArray(out.kopGallery)) delete out.kopGallery;
  return out;
}

export function stripRedundantSchoolMediaFromDoc(doc = null) {
  if (!doc || typeof doc !== 'object') return doc;
  const out = { ...doc };
  if (out.letterData && typeof out.letterData === 'object') {
    const ld = { ...out.letterData };
    if (typeof ld.kopImage === 'string' && ld.kopImage.length > 512) ld.kopImage = '';
    if (ld.schoolProfile && typeof ld.schoolProfile === 'object') {
      ld.schoolProfile = stripRedundantSchoolMediaFromProfile(ld.schoolProfile);
    }
    out.letterData = ld;
  }
  if (Array.isArray(out.blocks)) {
    out.blocks = out.blocks.map((blk) => {
      if (!blk || typeof blk !== 'object') return blk;
      if (blk.type === 'letterKop' && blk.school && typeof blk.school === 'object') {
        return { ...blk, school: stripRedundantSchoolMediaFromProfile(blk.school) };
      }
      return blk;
    });
  }
  return out;
}

export function compactPrivateWorkspacePayload(payload = {}) {
  if (!payload || typeof payload !== 'object') return {};
  const out = { ...payload };
  if (out.document && typeof out.document === 'object') {
    out.document = stripRedundantSchoolMediaFromDoc(out.document);
  }
  if (out.smartDocument && typeof out.smartDocument === 'object') {
    const sd = { ...out.smartDocument };
    if (sd.schoolProfile && typeof sd.schoolProfile === 'object') {
      sd.schoolProfile = stripRedundantSchoolMediaFromProfile(sd.schoolProfile);
    }
    if (sd.pendingDocModel && typeof sd.pendingDocModel === 'object') {
      sd.pendingDocModel = stripRedundantSchoolMediaFromDoc(sd.pendingDocModel);
    }
    if (sd.verification && typeof sd.verification === 'object') {
      const v = { ...sd.verification };
      if (typeof v.signerSignatureImage === 'string' && v.signerSignatureImage.length > 512) v.signerSignatureImage = '';
      sd.verification = v;
    }
    out.smartDocument = sd;
  }
  if (Array.isArray(out.chatSessions)) {
    out.chatSessions = out.chatSessions.slice(0, 40).map((s) => {
      if (!s || typeof s !== 'object') return s;
      const msgs = Array.isArray(s.messages) ? s.messages.slice(-30) : [];
      return {
        ...s,
        messages: msgs.map((m) => {
          if (!m || typeof m !== 'object') return m;
          const cleanM = { ...m };
          delete cleanM.appliedModel;
          delete cleanM.rawDocModel;
          delete cleanM.planSnapshot;
          if (Array.isArray(cleanM.attachments)) {
            cleanM.attachments = cleanM.attachments.map(({ base64Data, dataUrl, ...meta }) => meta);
          }
          if (typeof cleanM.text === 'string' && cleanM.text.length > 24000) {
            cleanM.text = `${cleanM.text.slice(0, 24000)}…`;
          }
          return cleanM;
        })
      };
    });
  }
  return out;
}

export async function getPrivateWorkspace(wsStore, unitId = 'smk', userId = '') {
  if (!userId) return null;
  const data = await wsStore.get(privateWorkspaceBlobKey(unitId, userId), { type: 'json' });
  return (data && typeof data === 'object') ? data : null;
}

export async function savePrivateWorkspace(wsStore, unitId = 'smk', userId = '', payload = {}) {
  if (!userId) return null;
  const key = privateWorkspaceBlobKey(unitId, userId);
  const existing = (await wsStore.get(key, { type: 'json' })) || {};
  const compacted = compactPrivateWorkspacePayload(payload);
  const next = {
    ...existing,
    unitId: normalizeUnitId(unitId),
    ownerUserId: userId,
    ...(compacted.document !== undefined ? { document: compacted.document } : {}),
    ...(compacted.smartDocument !== undefined ? { smartDocument: compacted.smartDocument } : {}),
    ...(compacted.currentLetterForm !== undefined ? { currentLetterForm: compacted.currentLetterForm } : {}),
    ...(compacted.letterOptions !== undefined ? { letterOptions: compacted.letterOptions } : {}),
    ...(compacted.activeVaultId !== undefined ? { activeVaultId: compacted.activeVaultId } : {}),
    ...(compacted.activeSmartVaultId !== undefined ? { activeSmartVaultId: compacted.activeSmartVaultId } : {}),
    ...(Array.isArray(compacted.chatSessions) ? { chatSessions: compacted.chatSessions } : {}),
    ...(compacted.activeChatId !== undefined ? { activeChatId: String(compacted.activeChatId || '') } : {}),
    ...(compacted.chatAutoApply !== undefined ? { chatAutoApply: Boolean(compacted.chatAutoApply) } : {}),
    updatedAt: new Date().toISOString()
  };
  await wsStore.setJSON(key, next);
  return next;
}

export function resolveRequestUnit(user, requestedUnit = '') {
  const userScope = normalizeUserUnitScope(user?.unitId, user?.role);
  const reqRaw = String(requestedUnit || '').trim().toLowerCase();
  if (reqRaw && !VALID_UNIT_IDS.includes(reqRaw)) {
    return { ok: false, status: 400, error: `Unit sekolah tidak dikenali: ${reqRaw}` };
  }
  if (userScope === 'all') {
    const defUnit = normalizeUnitId(user?.defaultUnit || 'smk');
    return { ok: true, unitId: reqRaw || defUnit, canSwitchUnits: true };
  }
  if (reqRaw && reqRaw !== userScope) {
    return {
      ok: false,
      status: 403,
      error: `Akun Anda terdaftar khusus unit ${userScope.toUpperCase()} dan tidak dapat mengakses data unit ${reqRaw.toUpperCase()}.`
    };
  }
  return { ok: true, unitId: userScope, canSwitchUnits: false };
}

export function getUnitDefaultsSnapshot(unitId = 'smk') {
  const unit = normalizeUnitId(unitId);
  return {
    unitId: unit,
    schoolProfile: getDefaultSchoolProfileForUnit(unit),
    kopGallery: getDefaultKopGalleryForUnit(unit)
  };
}

export const DEFAULT_PERMISSIONS = Object.freeze({
  allowTuSignPrincipal: false,
  allowTuSignKepsekDanTu: false,
  allowTuRevokePrincipalQr: false,
  allowTuManageApiVault: true,
  allowTuDeleteOutgoing: false,
  allowTuDeleteIncoming: true,
  updatedAt: '',
  updatedBy: 'system',
  updatedByRole: 'admin',
  note: 'Pengesahan atas nama Kepala Sekolah dikunci khusus Kepala Sekolah/Admin kecuali izin delegasi diaktifkan.'
});

const TOKEN_TTL_MS = 24 * 60 * 60 * 1000;

export function jsonResponse(payload, status = 200) {
  return new Response(JSON.stringify(payload), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store, max-age=0'
    }
  });
}

export function defaultWorkspaceStoreFactory() {
  return getStore({ name: WORKSPACE_STORE_NAME, consistency: 'strong' });
}

export function defaultVerificationStoreFactory() {
  return getStore({ name: VERIFICATION_STORE_NAME, consistency: 'strong' });
}

function getEnvValue(env, key, fallback = '') {
  if (env && typeof env === 'object' && env[key]) return String(env[key]);
  if (typeof globalThis.Netlify !== 'undefined' && globalThis.Netlify?.env?.get) {
    const v = globalThis.Netlify.env.get(key);
    if (v) return String(v);
  }
  if (typeof process !== 'undefined' && process.env && process.env[key]) {
    return String(process.env[key]);
  }
  return fallback;
}

export function hashPasswordWithSalt(password, existingSalt = '') {
  const salt = existingSalt || crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(String(password || ''), salt, 32).toString('hex');
  return { salt, hash: derived };
}

export function verifyPasswordHash(password, salt, expectedHashHex) {
  if (!password || !salt || !expectedHashHex) return false;
  try {
    const derivedBuf = crypto.scryptSync(String(password), String(salt), 32);
    const expectedBuf = Buffer.from(String(expectedHashHex), 'hex');
    if (derivedBuf.length !== expectedBuf.length) return false;
    return crypto.timingSafeEqual(derivedBuf, expectedBuf);
  } catch {
    return false;
  }
}

export function sha256Hex(value) {
  return crypto.createHash('sha256').update(String(value || '')).digest('hex');
}

/**
 * Menghasilkan sidik jari dokumen deterministik + segel kriptografi HMAC-SHA256
 * untuk catatan verifikasi QR agar isi surat resmi tidak dapat dipalsukan/dimanipulasi.
 */
export function buildCanonicalVerificationString(record = {}) {
  return [
    String(record.verificationId || '').trim(),
    String(record.unitId || 'smk').trim().toLowerCase(),
    String(record.nomorSurat || '-').trim(),
    String(record.title || '').trim(),
    String(record.perihal || '').trim(),
    String(record.recipientName || '-').trim(),
    String(record.tanggalSurat || '-').trim(),
    String(record.schoolName || '').trim(),
    String(record.signerRole || '').trim(),
    String(record.signerName || '').trim(),
    String(record.issuedAt || '').trim()
  ].join('|');
}

export function computeVerificationSeal(record = {}, secret = '') {
  const canonical = buildCanonicalVerificationString(record);
  const hashHex = sha256Hex(canonical).toUpperCase();
  const docFingerprint = `${hashHex.slice(0, 4)}-${hashHex.slice(4, 8)}-${hashHex.slice(8, 12)}-${hashHex.slice(12, 16)}`;
  if (!secret) {
    return { docFingerprint, signatureMac: '' };
  }
  const signatureMac = crypto
    .createHmac('sha256', String(secret))
    .update(canonical)
    .digest('hex');
  return { docFingerprint, signatureMac };
}

export function verifyVerificationSeal(record = {}, secret = '') {
  if (!record || typeof record !== 'object') {
    return { cryptoVerified: false, integrityStatus: 'invalid', docFingerprint: '' };
  }
  const { docFingerprint, signatureMac } = computeVerificationSeal(record, secret);
  if (!record.signatureMac) {
    return {
      cryptoVerified: false,
      integrityStatus: 'legacy',
      docFingerprint: record.docFingerprint || docFingerprint
    };
  }
  if (!secret) {
    return {
      cryptoVerified: false,
      integrityStatus: 'unverifiable',
      docFingerprint: record.docFingerprint || docFingerprint
    };
  }
  try {
    const incomingBuf = Buffer.from(String(record.signatureMac), 'hex');
    const expectedBuf = Buffer.from(signatureMac, 'hex');
    const match = incomingBuf.length === expectedBuf.length && crypto.timingSafeEqual(incomingBuf, expectedBuf);
    return {
      cryptoVerified: match,
      integrityStatus: match ? 'verified' : 'tampered',
      docFingerprint: record.docFingerprint || docFingerprint
    };
  } catch {
    return { cryptoVerified: false, integrityStatus: 'tampered', docFingerprint };
  }
}

// =========================================================================
// RATE LIMITER LOGIN (ANTI BRUTE-FORCE RINGAN DI MEMORI + OPSIONAL BLOB)
// =========================================================================
const LOGIN_RATE_WINDOW_MS = 10 * 60 * 1000; // 10 menit
const LOGIN_MAX_FAILURES = 8;
const loginAttemptsMap = new Map();

export function checkLoginRateLimit(key, nowMs = Date.now()) {
  const k = String(key || '').toLowerCase().trim();
  if (!k) return { allowed: true, remaining: LOGIN_MAX_FAILURES, retryAfterSec: 0 };
  const entry = loginAttemptsMap.get(k);
  if (!entry) return { allowed: true, remaining: LOGIN_MAX_FAILURES, retryAfterSec: 0 };
  if (nowMs - entry.firstFailAt > LOGIN_RATE_WINDOW_MS) {
    loginAttemptsMap.delete(k);
    return { allowed: true, remaining: LOGIN_MAX_FAILURES, retryAfterSec: 0 };
  }
  if (entry.count >= LOGIN_MAX_FAILURES) {
    const retryAfterSec = Math.max(1, Math.ceil((LOGIN_RATE_WINDOW_MS - (nowMs - entry.firstFailAt)) / 1000));
    return { allowed: false, remaining: 0, retryAfterSec };
  }
  return { allowed: true, remaining: Math.max(0, LOGIN_MAX_FAILURES - entry.count), retryAfterSec: 0 };
}

export function recordLoginFailure(key, nowMs = Date.now()) {
  const k = String(key || '').toLowerCase().trim();
  if (!k) return;
  const entry = loginAttemptsMap.get(k);
  if (!entry || (nowMs - entry.firstFailAt > LOGIN_RATE_WINDOW_MS)) {
    loginAttemptsMap.set(k, { count: 1, firstFailAt: nowMs });
  } else {
    entry.count += 1;
    loginAttemptsMap.set(k, entry);
  }
  // Cegah pertumbuhan memori tak terbatas
  if (loginAttemptsMap.size > 500) {
    for (const [ek, ev] of loginAttemptsMap.entries()) {
      if (nowMs - ev.firstFailAt > LOGIN_RATE_WINDOW_MS) loginAttemptsMap.delete(ek);
    }
  }
}

export function clearLoginFailures(key) {
  const k = String(key || '').toLowerCase().trim();
  if (k) loginAttemptsMap.delete(k);
}

function base64UrlEncode(input) {
  return Buffer.from(input).toString('base64url');
}

function base64UrlDecode(input) {
  return Buffer.from(String(input || ''), 'base64url').toString('utf8');
}

export async function resolveServerHmacSecret(wsStore, env) {
  const envSecret = getEnvValue(env, 'AUTH_SESSION_SECRET', '');
  if (envSecret && envSecret.length >= 16) return envSecret;

  const stored = await wsStore.get(BLOB_KEYS.SERVER_SECRET, { type: 'json' });
  if (stored?.secret) return stored.secret;

  const generated = crypto.randomBytes(32).toString('hex');
  await wsStore.setJSON(BLOB_KEYS.SERVER_SECRET, { secret: generated, createdAt: new Date().toISOString() }, { onlyIfNew: true });
  const reloaded = await wsStore.get(BLOB_KEYS.SERVER_SECRET, { type: 'json' });
  return reloaded?.secret || generated;
}

export function signSessionToken(user, secret) {
  const now = Date.now();
  const unitScope = normalizeUserUnitScope(user.unitId, user.role);
  const payload = {
    sub: user.id,
    username: user.username,
    role: user.role,
    unitId: unitScope,
    iat: now,
    exp: now + TOKEN_TTL_MS
  };
  const encoded = base64UrlEncode(JSON.stringify(payload));
  const sig = crypto.createHmac('sha256', String(secret)).update(encoded).digest('base64url');
  return `${encoded}.${sig}`;
}

export function verifySignedToken(token, secret) {
  const raw = String(token || '').trim();
  const parts = raw.split('.');
  if (parts.length !== 2) return null;
  const [encoded, incomingSig] = parts;
  if (!encoded || !incomingSig) return null;

  const expectedSig = crypto.createHmac('sha256', String(secret)).update(encoded).digest('base64url');
  const sigBuf = Buffer.from(incomingSig);
  const expBuf = Buffer.from(expectedSig);
  if (sigBuf.length !== expBuf.length || !crypto.timingSafeEqual(sigBuf, expBuf)) {
    return null;
  }

  try {
    const payload = JSON.parse(base64UrlDecode(encoded));
    if (!payload?.sub || !payload?.exp || Date.now() > Number(payload.exp)) {
      return null;
    }
    return payload;
  } catch {
    return null;
  }
}

export const BUILT_IN_USERNAMES = Object.freeze(['admin', 'kepsek', 'tu', 'kepsek_smp', 'tu_smp']);
export const BUILT_IN_USER_IDS = Object.freeze(['usr_admin_1', 'usr_kepsek_1', 'usr_tu_1', 'usr_kepsek_smp_1', 'usr_tu_smp_1']);

export function isSuperAdminUser(user) {
  if (!user || typeof user !== 'object') return false;
  return user.id === 'usr_admin_1' || String(user.username || '').trim().toLowerCase() === 'admin';
}

export function isProtectedBuiltInAccount(userOrUsername) {
  if (!userOrUsername) return false;
  if (typeof userOrUsername === 'string') {
    return BUILT_IN_USERNAMES.includes(userOrUsername.trim().toLowerCase());
  }
  const id = String(userOrUsername.id || '');
  const uname = String(userOrUsername.username || '').trim().toLowerCase();
  return BUILT_IN_USER_IDS.includes(id) || BUILT_IN_USERNAMES.includes(uname);
}

export function sanitizePublicUser(user) {
  if (!user) return null;
  const unitScope = normalizeUserUnitScope(user.unitId, user.role);
  return {
    id: user.id,
    username: user.username,
    displayName: user.displayName,
    role: user.role,
    unitId: unitScope,
    defaultUnit: normalizeUnitId(user.defaultUnit || (unitScope === 'all' ? 'smk' : unitScope)),
    active: user.active !== false,
    isDefaultAccount: Boolean(user.isDefaultAccount),
    isSuperAdmin: isSuperAdminUser(user),
    isBuiltInAccount: isProtectedBuiltInAccount(user),
    authSource: user.authSource || 'local',
    nip: user.nip || '',
    assignedClass: String(user.assignedClass || '').trim(),
    hasLocalPassword: Boolean(user.passwordSalt && user.passwordHash),
    createdAt: user.createdAt || '',
    updatedAt: user.updatedAt || '',
    lastLoginAt: user.lastLoginAt || ''
  };
}

export async function ensureInitialUsers(wsStore, env) {
  const nowIso = new Date().toISOString();
  const existing = await wsStore.get(BLOB_KEYS.USERS, { type: 'json' });
  if (Array.isArray(existing) && existing.length > 0) {
    let changed = false;
    let list = existing.map(u => {
      const normalizedScope = normalizeUserUnitScope(u.unitId, u.role);
      const normalizedDefault = normalizeUnitId(u.defaultUnit || (normalizedScope === 'all' ? 'smk' : normalizedScope));
      if (u.unitId !== normalizedScope || u.defaultUnit !== normalizedDefault) {
        changed = true;
        return { ...u, unitId: normalizedScope, defaultUnit: normalizedDefault };
      }
      return u;
    });

    const smpSeeded = await wsStore.get(BLOB_KEYS.USERS_SMP_SEEDED, { type: 'json' });
    if (!smpSeeded) {
      const kepsekSmpPass = getEnvValue(env, 'INITIAL_KEPSEK_SMP_PASSWORD', 'KepsekSmpAlHawari#2026');
      const tuSmpPass = getEnvValue(env, 'INITIAL_TU_SMP_PASSWORD', 'TuSmpAlHawari#2026');
      const smpSpecs = [
        { id: 'usr_kepsek_smp_1', username: 'kepsek_smp', displayName: 'Yangyang Budiman, S.Pd. (Kepala SMP IT Al-Hawari)', role: 'kepsek', unitId: 'smp', defaultUnit: 'smp', password: kepsekSmpPass },
        { id: 'usr_tu_smp_1', username: 'tu_smp', displayName: 'Yoga Yudistira (TU SMP IT Al-Hawari)', role: 'tu', unitId: 'smp', defaultUnit: 'smp', password: tuSmpPass }
      ];
      for (const spec of smpSpecs) {
        if (!list.some(u => String(u.username || '').toLowerCase() === spec.username)) {
          const { salt, hash } = hashPasswordWithSalt(spec.password);
          list.push({
            id: spec.id,
            username: spec.username,
            displayName: spec.displayName,
            role: spec.role,
            unitId: spec.unitId,
            defaultUnit: spec.defaultUnit,
            active: true,
            isDefaultAccount: true,
            passwordSalt: salt,
            passwordHash: hash,
            createdAt: nowIso,
            updatedAt: nowIso,
            lastLoginAt: ''
          });
          changed = true;
        }
      }
      await wsStore.setJSON(BLOB_KEYS.USERS_SMP_SEEDED, { seededAt: nowIso }, { onlyIfNew: true });
    }

    if (changed) {
      await wsStore.setJSON(BLOB_KEYS.USERS, list);
    }
    return list;
  }

  const adminPass = getEnvValue(env, 'INITIAL_ADMIN_PASSWORD', 'AdminAlHawari#2026');
  const kepsekPass = getEnvValue(env, 'INITIAL_KEPSEK_PASSWORD', 'KepsekAlHawari#2026');
  const tuPass = getEnvValue(env, 'INITIAL_TU_PASSWORD', 'TuAlHawari#2026');
  const kepsekSmpPass = getEnvValue(env, 'INITIAL_KEPSEK_SMP_PASSWORD', 'KepsekSmpAlHawari#2026');
  const tuSmpPass = getEnvValue(env, 'INITIAL_TU_SMP_PASSWORD', 'TuSmpAlHawari#2026');

  const specs = [
    { id: 'usr_admin_1', username: 'admin', displayName: 'Administrator Yayasan Al-Hawari', role: 'admin', unitId: 'all', defaultUnit: 'smk', password: adminPass },
    { id: 'usr_kepsek_1', username: 'kepsek', displayName: 'Dian Nurhamdani, S.Pd. (Kepala SMK IT Al-Hawari)', role: 'kepsek', unitId: 'smk', defaultUnit: 'smk', password: kepsekPass },
    { id: 'usr_tu_1', username: 'tu', displayName: 'Tanti Nurkomalasari (TU SMK IT Al-Hawari)', role: 'tu', unitId: 'smk', defaultUnit: 'smk', password: tuPass },
    { id: 'usr_kepsek_smp_1', username: 'kepsek_smp', displayName: 'Yangyang Budiman, S.Pd. (Kepala SMP IT Al-Hawari)', role: 'kepsek', unitId: 'smp', defaultUnit: 'smp', password: kepsekSmpPass },
    { id: 'usr_tu_smp_1', username: 'tu_smp', displayName: 'Yoga Yudistira (TU SMP IT Al-Hawari)', role: 'tu', unitId: 'smp', defaultUnit: 'smp', password: tuSmpPass }
  ];

  const users = specs.map(spec => {
    const { salt, hash } = hashPasswordWithSalt(spec.password);
    return {
      id: spec.id,
      username: spec.username,
      displayName: spec.displayName,
      role: spec.role,
      unitId: spec.unitId,
      defaultUnit: spec.defaultUnit,
      active: true,
      isDefaultAccount: true,
      passwordSalt: salt,
      passwordHash: hash,
      createdAt: nowIso,
      updatedAt: nowIso,
      lastLoginAt: ''
    };
  });

  await wsStore.setJSON(BLOB_KEYS.USERS, users, { onlyIfNew: true });
  await wsStore.setJSON(BLOB_KEYS.USERS_SMP_SEEDED, { seededAt: nowIso }, { onlyIfNew: true });
  return (await wsStore.get(BLOB_KEYS.USERS, { type: 'json' })) || users;
}

export async function getEffectivePermissions(wsStore, unitId = 'smk') {
  const stored = await getUnitBlob(wsStore, unitId, BLOB_KEYS.PERMISSIONS, { type: 'json' });
  return {
    ...DEFAULT_PERMISSIONS,
    ...(stored && typeof stored === 'object' ? stored : {})
  };
}

export function canUserUseSignerRole(user, permissions, requestedRole = 'kepala_sekolah') {
  if (!user || user.active === false) {
    return { allowed: false, reason: 'Akun pengguna tidak aktif.' };
  }
  const normalized = ['kepala_sekolah', 'tata_usaha', 'kepsek_dan_tu'].includes(requestedRole)
    ? requestedRole
    : 'kepala_sekolah';

  if (user.role === 'admin' || user.role === 'kepsek') {
    return { allowed: true, delegated: false };
  }

  if (user.role === 'tu') {
    if (normalized === 'tata_usaha') {
      return { allowed: true, delegated: false };
    }
    if (normalized === 'kepala_sekolah') {
      return permissions?.allowTuSignPrincipal === true
        ? { allowed: true, delegated: true }
        : {
            allowed: false,
            reason: 'Hak pengesahan atas nama Kepala Sekolah saat ini dikunci. Minta persetujuan Kepala Sekolah atau Admin pada menu Hak Akses.'
          };
    }
    if (normalized === 'kepsek_dan_tu') {
      return (permissions?.allowTuSignKepsekDanTu === true || permissions?.allowTuSignPrincipal === true)
        ? { allowed: true, delegated: true }
        : {
            allowed: false,
            reason: 'Hak pengesahan bersama Kepala Sekolah & TU belum diizinkan oleh Kepala Sekolah atau Admin.'
          };
    }
  }

  if (user.role === 'walas') {
    return {
      allowed: false,
      reason: 'Akun Wali Kelas hanya dapat mengajukan ACC ke Kepala Sekolah, tidak dapat menerbitkan QR langsung.'
    };
  }

  return { allowed: false, reason: 'Peran pengguna tidak dikenali.' };
}

export function canUserRevokeLetter(user, permissions, targetItem) {
  if (!user || user.active === false) return false;
  if (user.role === 'admin' || user.role === 'kepsek') return true;
  if (user.role === 'tu') {
    if (targetItem?.signerRole === 'tata_usaha') return true;
    return permissions?.allowTuRevokePrincipalQr === true;
  }
  return false;
}

export function mergeApiVaultData(existingVault = null, incomingItems = [], incomingActiveId = '') {
  const existingItems = Array.isArray(existingVault?.items) ? existingVault.items : [];
  const byId = new Map();

  for (const item of existingItems) {
    if (item?.id) byId.set(item.id, { ...item });
  }
  for (const item of (Array.isArray(incomingItems) ? incomingItems : [])) {
    if (!item?.id) continue;
    const prev = byId.get(item.id);
    if (!prev) {
      byId.set(item.id, { ...item });
    } else {
      const prevTs = Number(prev.updatedAt || prev.createdAt || 0);
      const nextTs = Number(item.updatedAt || item.createdAt || 0);
      if (nextTs >= prevTs) {
        byId.set(item.id, { ...prev, ...item });
      }
    }
  }

  const mergedItems = Array.from(byId.values());
  const resolvedActiveId = incomingActiveId
    || mergedItems.find(i => i.isActive)?.id
    || existingVault?.activeApiId
    || mergedItems[0]?.id
    || 'gemini-auto';

  return {
    activeApiId: resolvedActiveId,
    items: mergedItems.map(item => ({
      ...item,
      isActive: item.id === resolvedActiveId
    })),
    updatedAt: new Date().toISOString()
  };
}

export function mergeCollectionById(existingList = [], incomingList = [], deletedIds = []) {
  const deleteSet = new Set(Array.isArray(deletedIds) ? deletedIds : []);
  const byId = new Map();
  for (const item of (Array.isArray(existingList) ? existingList : [])) {
    if (item?.id && !deleteSet.has(item.id)) byId.set(item.id, item);
  }
  for (const item of (Array.isArray(incomingList) ? incomingList : [])) {
    if (item?.id && !deleteSet.has(item.id)) byId.set(item.id, item);
  }
  return Array.from(byId.values());
}

/**
 * Merges two collections by `id`, keeping whichever entry has a strictly newer timestamp.
 * Preserves primary ordering when timestamps match or are missing.
 */
export function mergeCollectionByNewest(primaryList = [], secondaryList = [], deletedIds = []) {
  const deleteSet = new Set(Array.isArray(deletedIds) ? deletedIds : []);
  const byId = new Map();
  const upsert = (item) => {
    if (!item?.id || deleteSet.has(item.id)) return;
    const prev = byId.get(item.id);
    if (!prev) {
      byId.set(item.id, item);
      return;
    }
    const prevTs = Date.parse(prev.updatedAt || prev.createdAt || '') || 0;
    const nextTs = Date.parse(item.updatedAt || item.createdAt || '') || 0;
    if (nextTs > prevTs) {
      byId.set(item.id, item);
    }
  };
  for (const item of (Array.isArray(primaryList) ? primaryList : [])) upsert(item);
  for (const item of (Array.isArray(secondaryList) ? secondaryList : [])) upsert(item);
  return Array.from(byId.values());
}

export async function claimNextOutgoingSequence(wsStore, outgoingList, year, preferredSeq = 0, unitId = 'smk') {
  const unit = normalizeUnitId(unitId);
  const targetYear = String(year || new Date().getFullYear());
  const sameYear = (Array.isArray(outgoingList) ? outgoingList : [])
    .filter(item => String(item.year || '') === targetYear);
  const currentMax = sameYear.reduce((max, item) => Math.max(max, Number(item.sequenceNumber) || 0), 0);
  let candidate = Math.max(currentMax + 1, Number(preferredSeq) || 0);

  for (let attempt = 0; attempt < 25; attempt += 1) {
    const claimKey = `u_${unit}__seq_claim_${targetYear}_${String(candidate).padStart(4, '0')}`;
    const res = await wsStore.setJSON(claimKey, {
      unitId: unit,
      year: targetYear,
      sequenceNumber: candidate,
      claimedAt: new Date().toISOString()
    }, { onlyIfNew: true });

    if (!res || res.modified !== false) {
      return candidate;
    }
    candidate += 1;
  }
  return candidate;
}

export function normalizeStorageQuotaObj(raw) {
  if (!raw || typeof raw !== 'object') return null;
  const limitBytes = Number(raw.limitBytes);
  if (!Number.isFinite(limitBytes) || limitBytes <= 0) return null;
  const usedBytes = Math.max(0, Number(raw.usedBytes) || 0);
  const freeBytes = Number.isFinite(Number(raw.freeBytes))
    ? Math.max(0, Number(raw.freeBytes))
    : Math.max(0, limitBytes - usedBytes);
  return {
    limitBytes,
    usedBytes,
    freeBytes,
    accountEmail: String(raw.accountEmail || '').trim(),
    source: String(raw.source || 'drive_app').trim(),
    fetchedAt: String(raw.fetchedAt || new Date().toISOString())
  };
}

export async function getDriveConfigSafe(wsStore, env) {
  const stored = (await wsStore.get(BLOB_KEYS.DRIVE_CONFIG, { type: 'json' })) || {};
  const envUrl = getEnvValue(env, 'GAS_WEBHOOK_URL', '');
  const envSecret = getEnvValue(env, 'GAS_WEBHOOK_SECRET', '');
  const envRootId = getEnvValue(env, 'DRIVE_ROOT_FOLDER_ID', '19nFdoJ4VOEgFmUe_heAFxoFEt-9U9Crw');

  const webhookUrl = String(envUrl || stored.webhookUrl || '').trim();
  const webhookSecret = String(envSecret || stored.webhookSecret || '').trim();
  const rootFolderId = String(stored.rootFolderId || envRootId || '19nFdoJ4VOEgFmUe_heAFxoFEt-9U9Crw').trim();
  const storageQuota = normalizeStorageQuotaObj(stored.storageQuota);

  return {
    internal: {
      webhookUrl,
      webhookSecret,
      rootFolderId
    },
    publicStatus: {
      configured: Boolean(webhookUrl && webhookSecret),
      rootFolderId,
      rootFolderUrl: stored.rootFolderUrl || `https://drive.google.com/drive/folders/${rootFolderId}`,
      sheetUrl: stored.sheetUrl || '',
      lastSyncAt: stored.lastSyncAt || '',
      lastError: stored.lastError || '',
      accountEmail: String(stored.accountEmail || storageQuota?.accountEmail || 'tuancraf1@gmail.com'),
      storageQuota
    }
  };
}

export async function callGasBridge(wsStore, env, action, payload = {}, fetchImpl = globalThis.fetch, options = {}) {
  const { internal } = await getDriveConfigSafe(wsStore, env);
  if (!internal.webhookUrl || !internal.webhookSecret) {
    return {
      ok: false,
      unconfigured: true,
      error: 'Webhook Apps Script Google Drive belum dikonfigurasi pada server.'
    };
  }
  if (typeof fetchImpl !== 'function') {
    return { ok: false, error: 'Fetch client tidak tersedia di runtime.' };
  }

  const timeoutMs = Math.max(1500, Number(options?.timeoutMs) || 28000);
  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;

  try {
    const res = await fetchImpl(internal.webhookUrl, {
      method: 'POST',
      redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        secret: internal.webhookSecret,
        action,
        rootFolderId: internal.rootFolderId,
        ...payload
      }),
      signal: controller?.signal
    });
    const text = await res.text();
    let json = {};
    try { json = text ? JSON.parse(text) : {}; } catch { json = { raw: text.slice(0, 300) }; }

    if (!res.ok || json.ok === false) {
      const errMsg = json.error || `Google Drive Bridge error (HTTP ${res.status}).`;
      const quotaExceeded = Boolean(json.quotaExceeded)
        || /limit exceeded:\s*drive|service invoked too many times|quota|rate limit/i.test(errMsg);
      await saveDriveStatusUpdate(wsStore, { lastError: errMsg });
      return { ok: false, error: errMsg, quotaExceeded, data: json };
    }

    const normalizedQuota = normalizeStorageQuotaObj(json.storageQuota);
    await saveDriveStatusUpdate(wsStore, {
      rootFolderId: json.rootFolderId || internal.rootFolderId,
      rootFolderUrl: json.rootFolderUrl || '',
      sheetUrl: json.sheetUrl || '',
      lastSyncAt: json.syncedAt || new Date().toISOString(),
      lastError: '',
      ...(normalizedQuota ? { storageQuota: normalizedQuota } : {}),
      ...(normalizedQuota?.accountEmail ? { accountEmail: normalizedQuota.accountEmail } : {})
    });

    return { ok: true, data: json };
  } catch (err) {
    const errMsg = err?.name === 'AbortError'
      ? 'Koneksi ke Google Apps Script Drive timeout (>28 detik).'
      : `Gagal menghubungi jembatan Google Drive (${err?.message || 'network error'}).`;
    await saveDriveStatusUpdate(wsStore, { lastError: errMsg });
    return { ok: false, error: errMsg };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

async function saveDriveStatusUpdate(wsStore, patch = {}) {
  try {
    const cur = (await wsStore.get(BLOB_KEYS.DRIVE_CONFIG, { type: 'json' })) || {};
    const next = { ...cur };
    if (patch.rootFolderId) next.rootFolderId = patch.rootFolderId;
    if (patch.rootFolderUrl) next.rootFolderUrl = patch.rootFolderUrl;
    if (patch.sheetUrl) next.sheetUrl = patch.sheetUrl;
    if (patch.lastSyncAt !== undefined) next.lastSyncAt = patch.lastSyncAt;
    if (patch.lastError !== undefined) next.lastError = patch.lastError;
    if (patch.storageQuota !== undefined) next.storageQuota = patch.storageQuota;
    if (patch.accountEmail) next.accountEmail = patch.accountEmail;
    await wsStore.setJSON(BLOB_KEYS.DRIVE_CONFIG, next);
  } catch {}
}

export async function getSyncMeta(wsStore, unitId = 'smk') {
  const meta = await getUnitBlob(wsStore, unitId, BLOB_KEYS.SYNC_META, { type: 'json' });
  if (meta && typeof meta === 'object') {
    return {
      rev: Number(meta.rev) || 1,
      updatedAt: meta.updatedAt || '',
      lastEvent: meta.lastEvent || 'init',
      pendingAccCount: Number(meta.pendingAccCount) || 0
    };
  }
  return { rev: 1, updatedAt: '', lastEvent: 'init', pendingAccCount: 0 };
}

export async function bumpSyncMeta(wsStore, lastEvent = 'update', outgoingList = null, unitId = 'smk') {
  const unit = normalizeUnitId(unitId);
  const prev = await getSyncMeta(wsStore, unit);
  const nextRev = Math.max(Date.now(), prev.rev + 1);
  let pendingAccCount = prev.pendingAccCount;
  if (Array.isArray(outgoingList)) {
    pendingAccCount = outgoingList.filter(i => i?.verificationStatus === 'pending_acc' || i?.accStatus === 'pending').length;
  }
  const meta = {
    rev: nextRev,
    updatedAt: new Date().toISOString(),
    lastEvent: String(lastEvent || 'update'),
    pendingAccCount
  };
  await setUnitBlob(wsStore, unit, BLOB_KEYS.SYNC_META, meta);

  // Ketika unit SMP menulis perubahan (termasuk Surat Keluar Mail Merge SMP),
  // naikkan pula rev sinkronisasi 'smk' agar pengguna lintas-unit (Admin/Kepsek/TU)
  // yang memantau dashboard gabungan langsung menerima pembaruan saat polling.
  if (unit === 'smp') {
    const smkPrev = await getSyncMeta(wsStore, 'smk');
    const smkNextRev = Math.max(nextRev, smkPrev.rev + 1);
    const smkMeta = {
      rev: smkNextRev,
      updatedAt: meta.updatedAt,
      lastEvent: `smp:${meta.lastEvent}`,
      pendingAccCount: smkPrev.pendingAccCount
    };
    await setUnitBlob(wsStore, 'smk', BLOB_KEYS.SYNC_META, smkMeta);
  }

  return meta;
}

export async function authenticateRequest(req, wsStore, env) {
  const authHeader = req.headers.get('authorization') || '';
  const bearer = authHeader.toLowerCase().startsWith('bearer ')
    ? authHeader.slice(7).trim()
    : '';
  if (!bearer) return null;

  const secret = await resolveServerHmacSecret(wsStore, env);
  const payload = verifySignedToken(bearer, secret);
  if (!payload) return null;

  const users = await ensureInitialUsers(wsStore, env);
  const user = users.find(u => u.id === payload.sub);
  if (!user || user.active === false) return null;

  return user;
}
