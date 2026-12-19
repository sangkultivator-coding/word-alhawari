/**
 * js/sync/workspaceClient.js - Klien API Server Netlify & Bridge Google Drive
 * Menangani autentikasi token sesi, sinkronisasi workspace multi-perangkat,
 * pengesahan QR, kontrol delegasi, dan unggah arsip .docx ke Google Drive.
 */

const TOKEN_STORAGE_KEY = 'ai_docbuilder_auth_token';
const ACTIVE_UNIT_STORAGE_KEY = 'ai_docbuilder_active_unit';

let unauthorizedCallback = null;
let inMemoryActiveUnitId = '';

export function onWorkspaceUnauthorized(cb) {
  unauthorizedCallback = typeof cb === 'function' ? cb : null;
}

export function getActiveWorkspaceUnitId() {
  if (inMemoryActiveUnitId) return inMemoryActiveUnitId;
  if (typeof localStorage === 'undefined') return 'smk';
  try {
    const val = String(localStorage.getItem(ACTIVE_UNIT_STORAGE_KEY) || '').trim().toLowerCase();
    return val === 'smp' ? 'smp' : 'smk';
  } catch {
    return 'smk';
  }
}

export function setActiveWorkspaceUnitId(unitId = 'smk') {
  const clean = String(unitId || '').trim().toLowerCase() === 'smp' ? 'smp' : 'smk';
  inMemoryActiveUnitId = clean;
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.setItem(ACTIVE_UNIT_STORAGE_KEY, clean);
  } catch {}
}

export function clearActiveWorkspaceUnitId() {
  inMemoryActiveUnitId = '';
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.removeItem(ACTIVE_UNIT_STORAGE_KEY);
  } catch {}
}

export function getStoredAuthToken() {
  if (typeof localStorage === 'undefined') return '';
  try {
    return localStorage.getItem(TOKEN_STORAGE_KEY) || '';
  } catch {
    return '';
  }
}

export function setStoredAuthToken(token) {
  if (typeof localStorage === 'undefined') return;
  try {
    if (token) {
      localStorage.setItem(TOKEN_STORAGE_KEY, token);
    } else {
      localStorage.removeItem(TOKEN_STORAGE_KEY);
    }
  } catch {}
}

export function clearStoredAuthToken() {
  setStoredAuthToken('');
}

export async function blobToBase64(blob) {
  if (!blob) return '';
  if (typeof blob.arrayBuffer === 'function') {
    const buf = await blob.arrayBuffer();
    const bytes = new Uint8Array(buf);
    let binary = '';
    const CHUNK = 0x8000;
    for (let i = 0; i < bytes.length; i += CHUNK) {
      binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
    }
    return btoa(binary);
  }
  return '';
}

export async function compressJsonToGzipBase64(value) {
  const rawJson = JSON.stringify(value);
  if (typeof CompressionStream !== 'function' || typeof Response !== 'function') {
    return { gzipB64: '', rawJson };
  }
  try {
    const stream = new Blob([rawJson], { type: 'application/json' })
      .stream()
      .pipeThrough(new CompressionStream('gzip'));
    const compressedBlob = await new Response(stream).blob();
    const gzipB64 = await blobToBase64(compressedBlob);
    return { gzipB64, rawJson };
  } catch {
    return { gzipB64: '', rawJson };
  }
}

async function requestWorkspace(action, { method = 'GET', query = null, body = null, requireAuth = true, timeoutMs = 20000, unitId = '' } = {}) {
  if (typeof fetch !== 'function') {
    return { ok: false, status: 0, error: 'Fetch tidak tersedia.' };
  }
  const token = getStoredAuthToken();
  if (requireAuth && !token) {
    return { ok: false, status: 401, unauthorized: true, error: 'Belum masuk akun.' };
  }

  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;

  try {
    const headers = {};
    if (token) headers['Authorization'] = `Bearer ${token}`;
    if (body !== null) headers['Content-Type'] = 'application/json';

    const params = new URLSearchParams({ action });
    if (requireAuth && unitId !== false) {
      const effectiveUnit = String(unitId || getActiveWorkspaceUnitId() || '').trim().toLowerCase();
      if (effectiveUnit === 'smp' || effectiveUnit === 'smk') {
        params.set('unit', effectiveUnit);
      }
    }
    if (query && typeof query === 'object') {
      for (const [k, v] of Object.entries(query)) {
        if (v !== undefined && v !== null) params.set(k, String(v));
      }
    }

    const res = await fetch(`/api/workspace?${params.toString()}`, {
      method,
      headers,
      cache: 'no-store',
      body: body !== null ? JSON.stringify(body) : undefined,
      signal: controller?.signal
    });

    const text = await res.text();
    let json = {};
    try { json = text ? JSON.parse(text) : {}; } catch { json = {}; }

    if (res.status === 401 && requireAuth) {
      clearStoredAuthToken();
      if (unauthorizedCallback) unauthorizedCallback(json.error || 'Sesi kedaluwarsa.');
    }

    if (!res.ok) {
      return {
        ok: false,
        status: res.status,
        unauthorized: res.status === 401,
        forbidden: res.status === 403,
        error: json.error || `Gagal terhubung ke server (HTTP ${res.status}).`,
        data: json
      };
    }

    return { ok: true, status: res.status, ...json };
  } catch (err) {
    return {
      ok: false,
      status: 0,
      offline: true,
      error: err?.name === 'AbortError'
        ? 'Permintaan ke server timeout.'
        : `Tidak dapat menjangkau server (${err?.message || 'offline'}).`
    };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

export function checkWorkspaceHealth() {
  return requestWorkspace('health', { method: 'GET', requireAuth: false, timeoutMs: 6000 });
}

export function loginWorkspace({ username, password }) {
  return requestWorkspace('login', {
    method: 'POST',
    requireAuth: false,
    body: { username, password }
  });
}

export function fetchSessionInfo() {
  return requestWorkspace('session', { method: 'GET' });
}

export function fetchWorkspaceBootstrap(unitId = '') {
  return requestWorkspace('bootstrap', { method: 'GET', timeoutMs: 25000, ...(unitId ? { unitId } : {}) });
}

export function fetchPrivateWorkspaceCloud(unitId = '') {
  return requestWorkspace('get_private_workspace', { method: 'GET', timeoutMs: 20000, ...(unitId ? { unitId } : {}) });
}

export async function savePrivateWorkspaceCloud(privateWorkspace, unitId = '') {
  const targetUnit = String(unitId || '').trim().toLowerCase();
  const payloadObj = privateWorkspace && typeof privateWorkspace === 'object' ? privateWorkspace : {};
  const { gzipB64, rawJson } = await compressJsonToGzipBase64(payloadObj);
  let body = { privateWorkspace: payloadObj };

  if (gzipB64 && (rawJson.length > 60_000 || gzipB64.length > 50_000)) {
    if (gzipB64.length <= INCOMING_DIRECT_B64_LIMIT) {
      body = { compressedPrivateWorkspaceGzipB64: gzipB64 };
    } else {
      const chunked = await uploadIncomingBase64InChunks(gzipB64, null, targetUnit);
      if (chunked.ok === false) return chunked;
      body = {
        privateWorkspaceUploadId: chunked.uploadId,
        privateWorkspaceTotalChunks: chunked.totalChunks,
        privateWorkspaceEncoding: 'gzip_b64'
      };
    }
  } else if (rawJson.length > INCOMING_DIRECT_B64_LIMIT) {
    const rawB64 = await blobToBase64(new Blob([rawJson], { type: 'application/json' }));
    const chunked = await uploadIncomingBase64InChunks(rawB64, null, targetUnit);
    if (chunked.ok === false) return chunked;
    body = {
      privateWorkspaceUploadId: chunked.uploadId,
      privateWorkspaceTotalChunks: chunked.totalChunks,
      privateWorkspaceEncoding: 'raw_b64'
    };
  }

  return requestWorkspace('save_private_workspace', {
    method: 'POST',
    body,
    timeoutMs: 30000,
    ...(targetUnit ? { unitId: targetUnit } : {})
  });
}

export async function saveWorkspaceStatePatch(patch = {}, unitId = '') {
  const nextPatch = { ...patch };
  const targetUnit = String(unitId || nextPatch.activeUnitId || '').trim().toLowerCase();
  if (Array.isArray(nextPatch.letterVault)) {
    const { gzipB64, rawJson } = await compressJsonToGzipBase64(nextPatch.letterVault);
    if (nextPatch.syncDriveItem?.item && typeof nextPatch.syncDriveItem.item === 'object') {
      const dItem = nextPatch.syncDriveItem.item;
      nextPatch.syncDriveItem = {
        ...nextPatch.syncDriveItem,
        item: {
          ...dItem,
          versionHistory: undefined,
          smartPagesSnapshot: dItem.smartPagesSnapshot
            ? { pageCount: Array.isArray(dItem.smartPagesSnapshot.pages) ? dItem.smartPagesSnapshot.pages.length : 0 }
            : undefined
        }
      };
    }
    if (gzipB64 && (rawJson.length > 80_000 || gzipB64.length > 60_000)) {
      if (gzipB64.length <= INCOMING_DIRECT_B64_LIMIT) {
        nextPatch.compressedLetterVaultGzipB64 = gzipB64;
        delete nextPatch.letterVault;
      } else {
        const chunked = await uploadIncomingBase64InChunks(gzipB64, null, targetUnit);
        if (chunked.ok === false) return chunked;
        nextPatch.letterVaultUploadId = chunked.uploadId;
        nextPatch.letterVaultTotalChunks = chunked.totalChunks;
        nextPatch.letterVaultEncoding = 'gzip_b64';
        delete nextPatch.letterVault;
      }
    } else if (rawJson.length > INCOMING_DIRECT_B64_LIMIT) {
      const rawB64 = await blobToBase64(new Blob([rawJson], { type: 'application/json' }));
      const chunked = await uploadIncomingBase64InChunks(rawB64, null, targetUnit);
      if (chunked.ok === false) return chunked;
      nextPatch.letterVaultUploadId = chunked.uploadId;
      nextPatch.letterVaultTotalChunks = chunked.totalChunks;
      nextPatch.letterVaultEncoding = 'raw_b64';
      delete nextPatch.letterVault;
    }
  }
  return requestWorkspace('save_state', {
    method: 'POST',
    body: nextPatch,
    timeoutMs: 35000,
    ...(targetUnit ? { unitId: targetUnit } : {})
  });
}

export function migrateLocalStateCloud(localData) {
  return requestWorkspace('migrate_local', { method: 'POST', body: localData, timeoutMs: 30000 });
}

function stripHeavyProfileFields(sp = null) {
  if (!sp || typeof sp !== 'object') return sp;
  const out = { ...sp };
  if (typeof out.kopImage === 'string' && out.kopImage.length > 512) out.kopImage = '';
  if (typeof out.logo === 'string' && out.logo.length > 512) out.logo = '';
  if (typeof out.principalSignatureImage === 'string' && out.principalSignatureImage.length > 512) out.principalSignatureImage = '';
  if (typeof out.adminFinanceSignatureImage === 'string' && out.adminFinanceSignatureImage.length > 512) out.adminFinanceSignatureImage = '';
  if (typeof out.smpPrincipalSignatureImage === 'string' && out.smpPrincipalSignatureImage.length > 512) out.smpPrincipalSignatureImage = '';
  if (out.smpProfile && typeof out.smpProfile === 'object') {
    out.smpProfile = stripHeavyProfileFields(out.smpProfile);
  }
  if (Array.isArray(out.kopGallery)) delete out.kopGallery;
  return out;
}

function stripHeavyMediaForOutgoingMetadata(doc = null) {
  if (!doc || typeof doc !== 'object') return doc;
  const cloned = { ...doc };
  if (cloned.letterData && typeof cloned.letterData === 'object') {
    const ld = { ...cloned.letterData };
    if (typeof ld.kopImage === 'string' && ld.kopImage.length > 512) ld.kopImage = '';
    if (ld.schoolProfile && typeof ld.schoolProfile === 'object') {
      ld.schoolProfile = stripHeavyProfileFields(ld.schoolProfile);
    }
    cloned.letterData = ld;
  }
  if (Array.isArray(cloned.blocks)) {
    cloned.blocks = cloned.blocks.map((blk) => {
      if (blk?.type === 'letterKop' && blk.school && typeof blk.school === 'object') {
        return { ...blk, school: stripHeavyProfileFields(blk.school) };
      }
      return blk;
    });
  }
  return cloned;
}

async function sendOutgoingActionWithMedia(action, payload = {}, unitId = '') {
  const rawEntry = payload?.entry;
  if (!rawEntry || typeof rawEntry !== 'object') {
    return requestWorkspace(action, {
      method: 'POST',
      body: payload,
      timeoutMs: 35000,
      ...(unitId ? { unitId } : {})
    });
  }

  const nextEntry = { ...rawEntry };
  // Hindari mengirim duplikat document + documentSnapshot secara bersamaan
  if (nextEntry.document && nextEntry.documentSnapshot) {
    delete nextEntry.document;
  }

  const snap = nextEntry.smartPagesSnapshot;
  if (snap && Array.isArray(snap.pages) && snap.pages.length > 0) {
    if (nextEntry.documentSnapshot) {
      nextEntry.documentSnapshot = stripHeavyMediaForOutgoingMetadata(nextEntry.documentSnapshot);
    }
    const { gzipB64, rawJson } = await compressJsonToGzipBase64(snap);
    const shouldExternalize = nextEntry.isCombinedMailMerge || rawJson.length > 80_000;
    if (shouldExternalize) {
      if (gzipB64 && gzipB64.length <= INCOMING_DIRECT_B64_LIMIT) {
        nextEntry.compressedSnapshotGzipB64 = gzipB64;
        nextEntry.snapshotPageCount = snap.pages.length;
        nextEntry.hasExternalSnapshot = true;
        delete nextEntry.smartPagesSnapshot;
      } else if (gzipB64) {
        const chunked = await uploadIncomingBase64InChunks(gzipB64, null, unitId);
        if (chunked.ok === false) return chunked;
        nextEntry.snapshotUploadId = chunked.uploadId;
        nextEntry.snapshotTotalChunks = chunked.totalChunks;
        nextEntry.snapshotEncoding = 'gzip_b64';
        nextEntry.snapshotPageCount = snap.pages.length;
        nextEntry.hasExternalSnapshot = true;
        delete nextEntry.smartPagesSnapshot;
      } else if (rawJson.length > INCOMING_DIRECT_B64_LIMIT) {
        const rawB64 = await blobToBase64(new Blob([rawJson], { type: 'application/json' }));
        const chunked = await uploadIncomingBase64InChunks(rawB64, null, unitId);
        if (chunked.ok === false) return chunked;
        nextEntry.snapshotUploadId = chunked.uploadId;
        nextEntry.snapshotTotalChunks = chunked.totalChunks;
        nextEntry.snapshotEncoding = 'raw_b64';
        nextEntry.snapshotPageCount = snap.pages.length;
        nextEntry.hasExternalSnapshot = true;
        delete nextEntry.smartPagesSnapshot;
      }
    }
  }

  const nextPayload = { ...payload };
  const rawPdfB64 = String(nextPayload.pdfBase64 || '').trim();
  if (rawPdfB64.length > INCOMING_DIRECT_B64_LIMIT) {
    const chunkedPdf = await uploadIncomingBase64InChunks(rawPdfB64, null, unitId);
    if (chunkedPdf.ok === false) return chunkedPdf;
    nextPayload.pdfUploadId = chunkedPdf.uploadId;
    nextPayload.pdfTotalChunks = chunkedPdf.totalChunks;
    delete nextPayload.pdfBase64;
  }

  return requestWorkspace(action, {
    method: 'POST',
    body: {
      ...nextPayload,
      entry: nextEntry
    },
    timeoutMs: 40000,
    ...(unitId ? { unitId } : {})
  });
}

export async function recordOutgoingCloud(payload = {}, unitId = '') {
  return sendOutgoingActionWithMedia('record_outgoing', payload, unitId);
}

export async function updateOutgoingFromEditorCloud(payload = {}, unitId = '') {
  return sendOutgoingActionWithMedia('update_outgoing_from_editor', payload, unitId);
}

export async function saveOutgoingPdfCloud({ outgoingId, pdfBase64, archivedPdfMeta } = {}, unitId = '') {
  const b64 = String(pdfBase64 || '').trim();
  if (!outgoingId || !b64) return { ok: false, error: 'Data PDF tidak lengkap.' };
  const body = {
    outgoingId,
    archivedPdfMeta: archivedPdfMeta || null
  };
  if (b64.length > INCOMING_DIRECT_B64_LIMIT) {
    const chunked = await uploadIncomingBase64InChunks(b64, null, unitId);
    if (chunked.ok === false) return chunked;
    body.pdfUploadId = chunked.uploadId;
    body.pdfTotalChunks = chunked.totalChunks;
  } else {
    body.pdfBase64 = b64;
  }
  return requestWorkspace('save_outgoing_pdf', {
    method: 'POST',
    body,
    timeoutMs: 35000,
    ...(unitId ? { unitId } : {})
  });
}

export function fetchOutgoingDetailCloud(outgoingId, unitId = '') {
  return requestWorkspace('get_outgoing_detail', {
    method: 'GET',
    query: { id: outgoingId },
    timeoutMs: 30000,
    ...(unitId ? { unitId } : {})
  });
}

export function fetchVaultDetailCloud(vaultId, unitId = '') {
  return requestWorkspace('get_vault_detail', {
    method: 'GET',
    query: { id: vaultId },
    timeoutMs: 30000,
    ...(unitId ? { unitId } : {})
  });
}

export function authorizeOutgoingCloud(payload, unitId = '') {
  return requestWorkspace('authorize_outgoing', {
    method: 'POST',
    body: payload,
    timeoutMs: 25000,
    ...(unitId ? { unitId } : {})
  });
}

export function revokeOutgoingCloud(payload) {
  return requestWorkspace('revoke_outgoing', { method: 'POST', body: payload, timeoutMs: 20000 });
}

export function updateOutgoingQrPlacementCloud(outgoingId, qrPlacement, unitId = '', extra = {}) {
  const body = { outgoingId, qrPlacement };
  if (extra?.smartPagesSnapshot && typeof extra.smartPagesSnapshot === 'object') {
    body.smartPagesSnapshot = extra.smartPagesSnapshot;
  }
  return requestWorkspace('update_outgoing_qr', {
    method: 'POST',
    body,
    ...(unitId ? { unitId } : {}),
    timeoutMs: 18000
  });
}

export function replaceOutgoingQrCloud(payload, unitId = '') {
  return requestWorkspace('replace_outgoing_qr', {
    method: 'POST',
    body: payload,
    ...(unitId ? { unitId } : {}),
    timeoutMs: 25000
  });
}

export function deleteOutgoingCloud(outgoingId, options = {}) {
  const opts = typeof options === 'string' ? { unitId: options } : (options || {});
  const { unitId = '', verificationId = '', fromQrDelete = false } = opts;
  return requestWorkspace('delete_outgoing', {
    method: 'POST',
    body: {
      outgoingId,
      ...(verificationId ? { verificationId } : {}),
      ...(fromQrDelete ? { fromQrDelete: true } : {})
    },
    ...(unitId ? { unitId } : {}),
    timeoutMs: 18000
  });
}

export function updatePermissionsCloud(permissions) {
  return requestWorkspace('update_permissions', { method: 'POST', body: { permissions } });
}

export function manageUsersCloud(payload) {
  return requestWorkspace('manage_users', { method: 'POST', body: payload });
}

export function changeOwnPasswordCloud({ oldPassword, newPassword }) {
  return requestWorkspace('change_password', { method: 'POST', body: { oldPassword, newPassword } });
}

export function configureDriveCloud(payload) {
  return requestWorkspace('configure_drive', { method: 'POST', body: payload, timeoutMs: 25000 });
}

export function syncDriveCloud(payload = {}) {
  return requestWorkspace('sync_drive', { method: 'POST', body: payload, timeoutMs: 35000 });
}

export function pollWorkspaceUpdates(sinceRev = 0, { lite = true, unitId = '' } = {}) {
  return requestWorkspace('poll_updates', {
    method: 'GET',
    query: {
      since: Number(sinceRev) || 0,
      ...(lite ? { lite: '1' } : {})
    },
    ...(unitId ? { unitId } : {}),
    timeoutMs: 12000
  });
}

export function requestAccCloud(payload, unitId = '') {
  return requestWorkspace('request_acc', {
    method: 'POST',
    body: payload,
    timeoutMs: 25000,
    ...(unitId ? { unitId } : {})
  });
}

export function approveAccCloud(payload) {
  return requestWorkspace('approve_acc', { method: 'POST', body: payload, timeoutMs: 35000 });
}

export function rejectAccCloud(payload) {
  return requestWorkspace('reject_acc', { method: 'POST', body: payload, timeoutMs: 20000 });
}

export function cancelAccCloud(outgoingId) {
  return requestWorkspace('cancel_acc', { method: 'POST', body: { outgoingId }, timeoutMs: 15000 });
}

const INCOMING_DIRECT_B64_LIMIT = 3_800_000; // ~2.85 MB biner aman dalam 1 request JSON Netlify (< 6 MB)
const INCOMING_CHUNK_B64_SIZE = 2_800_000;   // ~2.1 MB biner per chunk agar selalu jauh di bawah limit 6 MB Netlify

async function uploadIncomingBase64InChunks(fileBase64 = '', onProgress = null, unitId = '') {
  const b64 = String(fileBase64 || '').trim();
  if (!b64 || b64.length <= INCOMING_DIRECT_B64_LIMIT) {
    return { directFileBase64: b64, uploadId: '', totalChunks: 0 };
  }
  const uploadId = `up-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const totalChunks = Math.ceil(b64.length / INCOMING_CHUNK_B64_SIZE);
  for (let i = 0; i < totalChunks; i++) {
    const chunkData = b64.slice(i * INCOMING_CHUNK_B64_SIZE, (i + 1) * INCOMING_CHUNK_B64_SIZE);
    onProgress?.({
      percent: Math.round(((i + 0.5) / (totalChunks + 1)) * 100),
      label: `Mengunggah bagian ${i + 1}/${totalChunks} ke server...`
    });
    const chunkRes = await requestWorkspace('upload_incoming_chunk', {
      method: 'POST',
      body: { uploadId, chunkIndex: i, totalChunks, chunkData },
      timeoutMs: 35000,
      ...(unitId ? { unitId } : {})
    });
    if (!chunkRes.ok) {
      return { ok: false, error: chunkRes.error || `Gagal mengunggah bagian ${i + 1}/${totalChunks}.` };
    }
  }
  onProgress?.({ percent: 90, label: 'Menggabungkan berkas & mengirim ke Google Drive...' });
  return { ok: true, directFileBase64: '', uploadId, totalChunks };
}

export async function recordIncomingCloud(payload = {}, options = {}) {
  const onProgress = typeof options?.onProgress === 'function' ? options.onProgress : null;
  const rawB64 = String(payload.fileBase64 || '').trim();
  if (rawB64.length > INCOMING_DIRECT_B64_LIMIT) {
    const chunked = await uploadIncomingBase64InChunks(rawB64, onProgress);
    if (chunked.ok === false) return chunked;
    return requestWorkspace('record_incoming', {
      method: 'POST',
      body: {
        entry: payload.entry,
        uploadId: chunked.uploadId,
        totalChunks: chunked.totalChunks
      },
      timeoutMs: 60000
    });
  }
  return requestWorkspace('record_incoming', { method: 'POST', body: payload, timeoutMs: 45000 });
}

export async function fetchIncomingFileCloud(incomingId) {
  const firstRes = await requestWorkspace('get_incoming_file', {
    method: 'GET',
    query: { id: incomingId },
    timeoutMs: 35000
  });
  if (!firstRes.ok || !firstRes.chunked || !firstRes.totalChunks) {
    return firstRes;
  }
  const totalChunks = Number(firstRes.totalChunks) || 0;
  const chunkSize = Number(firstRes.chunkSize) || INCOMING_CHUNK_B64_SIZE;
  const pieces = [];
  for (let i = 0; i < totalChunks; i++) {
    const cRes = await requestWorkspace('get_incoming_file', {
      method: 'GET',
      query: { id: incomingId, chunkIndex: i, chunkSize },
      timeoutMs: 35000
    });
    if (!cRes.ok || typeof cRes.chunkData !== 'string') {
      return { ok: false, error: cRes.error || `Gagal mengambil bagian berkas ${i + 1}/${totalChunks}.` };
    }
    pieces.push(cRes.chunkData);
  }
  return {
    ...firstRes,
    fileBase64: pieces.join('')
  };
}

export async function syncIncomingDriveCloud(incomingId, fileBase64 = '', options = {}) {
  const onProgress = typeof options?.onProgress === 'function' ? options.onProgress : null;
  const rawB64 = String(fileBase64 || '').trim();
  if (rawB64.length > INCOMING_DIRECT_B64_LIMIT) {
    // Cek dulu apakah server cloud sudah menyimpan salinannya (hemat bandwidth)
    const directRes = await requestWorkspace('sync_incoming_drive', {
      method: 'POST',
      body: { incomingId },
      timeoutMs: 50000
    });
    if (directRes.ok || directRes.status !== 404) {
      return directRes;
    }
    const chunked = await uploadIncomingBase64InChunks(rawB64, onProgress);
    if (chunked.ok === false) return chunked;
    return requestWorkspace('sync_incoming_drive', {
      method: 'POST',
      body: { incomingId, uploadId: chunked.uploadId, totalChunks: chunked.totalChunks },
      timeoutMs: 60000
    });
  }
  return requestWorkspace('sync_incoming_drive', {
    method: 'POST',
    body: { incomingId, ...(rawB64 ? { fileBase64: rawB64 } : {}) },
    timeoutMs: 45000
  });
}

export function deleteIncomingCloud(incomingId) {
  return requestWorkspace('delete_incoming', { method: 'POST', body: { incomingId }, timeoutMs: 20000 });
}

// --- GUDANG DOKUMEN MASSAL NON-PERSURATAN (PDF, WORD, EXCEL) ---
export async function recordGeneralDocCloud(payload = {}, options = {}) {
  const onProgress = typeof options?.onProgress === 'function' ? options.onProgress : null;
  const rawB64 = String(payload.fileBase64 || '').trim();
  if (rawB64.length > INCOMING_DIRECT_B64_LIMIT) {
    const chunked = await uploadIncomingBase64InChunks(rawB64, onProgress);
    if (chunked.ok === false) return chunked;
    return requestWorkspace('record_general_doc', {
      method: 'POST',
      body: {
        entry: payload.entry,
        uploadId: chunked.uploadId,
        totalChunks: chunked.totalChunks
      },
      timeoutMs: 60000
    });
  }
  return requestWorkspace('record_general_doc', { method: 'POST', body: payload, timeoutMs: 45000 });
}

export async function fetchGeneralDocFileCloud(docId) {
  const firstRes = await requestWorkspace('get_general_doc_file', {
    method: 'GET',
    query: { id: docId },
    timeoutMs: 35000
  });
  if (!firstRes.ok || !firstRes.chunked || !firstRes.totalChunks) {
    return firstRes;
  }
  const totalChunks = Number(firstRes.totalChunks) || 0;
  const chunkSize = Number(firstRes.chunkSize) || INCOMING_CHUNK_B64_SIZE;
  const pieces = [];
  for (let i = 0; i < totalChunks; i++) {
    const cRes = await requestWorkspace('get_general_doc_file', {
      method: 'GET',
      query: { id: docId, chunkIndex: i, chunkSize },
      timeoutMs: 35000
    });
    if (!cRes.ok || typeof cRes.chunkData !== 'string') {
      return { ok: false, error: cRes.error || `Gagal mengambil bagian berkas ${i + 1}/${totalChunks}.` };
    }
    pieces.push(cRes.chunkData);
  }
  return {
    ...firstRes,
    fileBase64: pieces.join('')
  };
}

export function updateGeneralDocCloud(payload = {}) {
  return requestWorkspace('update_general_doc', { method: 'POST', body: payload, timeoutMs: 25000 });
}

export async function syncGeneralDocDriveCloud(docId, fileBase64 = '', options = {}) {
  const onProgress = typeof options?.onProgress === 'function' ? options.onProgress : null;
  const rawB64 = String(fileBase64 || '').trim();
  if (rawB64.length > INCOMING_DIRECT_B64_LIMIT) {
    const directRes = await requestWorkspace('sync_general_doc_drive', {
      method: 'POST',
      body: { docId },
      timeoutMs: 50000
    });
    if (directRes.ok || directRes.status !== 404) {
      return directRes;
    }
    const chunked = await uploadIncomingBase64InChunks(rawB64, onProgress);
    if (chunked.ok === false) return chunked;
    return requestWorkspace('sync_general_doc_drive', {
      method: 'POST',
      body: { docId, uploadId: chunked.uploadId, totalChunks: chunked.totalChunks },
      timeoutMs: 60000
    });
  }
  return requestWorkspace('sync_general_doc_drive', {
    method: 'POST',
    body: { docId, ...(rawB64 ? { fileBase64: rawB64 } : {}) },
    timeoutMs: 45000
  });
}

export function deleteGeneralDocCloud(docIdOrIds) {
  const body = Array.isArray(docIdOrIds)
    ? { docIds: docIdOrIds }
    : { docId: docIdOrIds };
  return requestWorkspace('delete_general_doc', { method: 'POST', body, timeoutMs: 30000 });
}

export function saveGeneralDocFoldersCloud(folders = []) {
  return requestWorkspace('save_general_doc_folders', {
    method: 'POST',
    body: { folders: Array.isArray(folders) ? folders : [] },
    timeoutMs: 20000
  });
}

export function fetchDriveStorageQuotaCloud({ force = false } = {}) {
  return requestWorkspace('drive_storage_quota', {
    method: 'GET',
    query: force ? { force: '1' } : {},
    timeoutMs: 18000
  });
}

// --- JEMBATAN DATA SEKOLAH LIVE (SIMDIK CORE API AL-HAWARI) ---
let cachedSimdikRombels = null;
let cachedSimdikRombelsAt = 0;
let cachedSimdikTeachers = null;
let cachedSimdikTeachersAt = 0;
const SIMDIK_CLIENT_CACHE_TTL_MS = 90_000;

export function clearSimdikClientCache() {
  cachedSimdikRombels = null;
  cachedSimdikRombelsAt = 0;
  cachedSimdikTeachers = null;
  cachedSimdikTeachersAt = 0;
}

export function fetchSimdikStudentsCloud(query = {}) {
  return requestWorkspace('simdik_students', {
    method: 'GET',
    query,
    timeoutMs: 28000
  });
}

export async function fetchSimdikTeachersCloud(query = {}, { forceRefresh = false } = {}) {
  const hasFilter = Boolean(query && (query.q || query.page));
  if (!forceRefresh && !hasFilter && cachedSimdikTeachers && (Date.now() - cachedSimdikTeachersAt < SIMDIK_CLIENT_CACHE_TTL_MS)) {
    return cachedSimdikTeachers;
  }
  const res = await requestWorkspace('simdik_teachers', {
    method: 'GET',
    query,
    timeoutMs: 22000
  });
  if (res.ok && !hasFilter) {
    cachedSimdikTeachers = res;
    cachedSimdikTeachersAt = Date.now();
  }
  return res;
}

export async function fetchSimdikRombelsCloud(query = {}, { forceRefresh = false } = {}) {
  const cacheKey = JSON.stringify(query || {});
  if (!forceRefresh && cachedSimdikRombels?.key === cacheKey && (Date.now() - cachedSimdikRombelsAt < SIMDIK_CLIENT_CACHE_TTL_MS)) {
    return cachedSimdikRombels.data;
  }
  const res = await requestWorkspace('simdik_rombels', {
    method: 'GET',
    query,
    timeoutMs: 20000
  });
  if (res.ok) {
    cachedSimdikRombels = { key: cacheKey, data: res };
    cachedSimdikRombelsAt = Date.now();
  }
  return res;
}

export async function configureSimdikCloud(payload = {}) {
  clearSimdikClientCache();
  return requestWorkspace('configure_simdik', {
    method: 'POST',
    body: payload,
    timeoutMs: 30000
  });
}

export async function syncSimdikDirectoryCloud() {
  clearSimdikClientCache();
  return requestWorkspace('sync_simdik_directory', {
    method: 'POST',
    body: {},
    timeoutMs: 30000
  });
}

function uint8ToBase64(bytes) {
  let binary = '';
  const CHUNK = 0x8000;
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
  }
  return btoa(binary);
}

function base64ToUint8(b64) {
  const clean = String(b64 || '').replace(/\s+/g, '');
  const bin = atob(clean);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

async function deriveBackupAesKey(passphrase, saltBytes) {
  const enc = new TextEncoder();
  const baseKey = await crypto.subtle.importKey(
    'raw',
    enc.encode(String(passphrase || '')),
    { name: 'PBKDF2' },
    false,
    ['deriveKey']
  );
  return crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt: saltBytes, iterations: 100000, hash: 'SHA-256' },
    baseKey,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
}

/**
 * Mengunduh seluruh cadangan Cloud (Gudang Surat, Surat Keluar, Surat Masuk, Kop, & Pengguna)
 * dalam format terkompresi (.json.gz, siap migrasi Hostinger VPS) atau terenkripsi AES-256-GCM (.enc) jika sandi diisi.
 */
export async function exportCloudBackupData({ passphrase = '' } = {}) {
  const res = await requestWorkspace('export_backup', {
    method: 'GET',
    timeoutMs: 45000
  });
  if (!res?.ok || !res.compressedBackupGzipB64) {
    return { ok: false, error: res?.error || 'Gagal mengunduh cadangan penuh dari server.' };
  }
  const gzBytes = base64ToUint8(res.compressedBackupGzipB64);
  const dateSlug = new Date().toISOString().slice(0, 10);
  const cleanPass = String(passphrase || '').trim();

  if (cleanPass && typeof crypto !== 'undefined' && crypto.subtle) {
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const key = await deriveBackupAesKey(cleanPass, salt);
    const cipherBuf = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, gzBytes);
    const envelope = JSON.stringify({
      format: 'alhawari-encrypted-backup-v1',
      encoding: 'gzip_b64',
      kdf: 'PBKDF2-SHA256-100000',
      saltB64: uint8ToBase64(salt),
      ivB64: uint8ToBase64(iv),
      cipherB64: uint8ToBase64(new Uint8Array(cipherBuf))
    });
    return {
      ok: true,
      encrypted: true,
      filename: `Backup_AlHawari_Encrypted_${dateSlug}.enc`,
      blob: new Blob([envelope], { type: 'application/octet-stream' }),
      stats: res.stats || {}
    };
  }

  return {
    ok: true,
    encrypted: false,
    filename: `Backup_AlHawari_Full_${dateSlug}.json.gz`,
    blob: new Blob([gzBytes], { type: 'application/gzip' }),
    stats: res.stats || {}
  };
}

/**
 * Memulihkan cadangan Cloud dari berkas .json, .json.gz, atau .enc (terenkripsi AES-256-GCM).
 * Mendukung upload terpotong (chunked) otomatis agar aman dari batas 6 MB serverless.
 */
export async function restoreCloudBackupFile(file, { passphrase = '', onProgress = null } = {}) {
  if (!file) {
    return { ok: false, error: 'Pilih berkas cadangan terlebih dahulu.' };
  }
  onProgress?.({ percent: 8, label: 'Membaca & memverifikasi berkas cadangan...' });
  const buf = await file.arrayBuffer();
  const rawBytes = new Uint8Array(buf);
  let gzipB64 = '';
  let directBackupObj = null;

  const isGzipMagic = rawBytes.length >= 2 && rawBytes[0] === 0x1f && rawBytes[1] === 0x8b;
  if (isGzipMagic) {
    gzipB64 = uint8ToBase64(rawBytes);
  } else {
    const text = new TextDecoder().decode(rawBytes).trim();
    let parsed;
    try {
      parsed = JSON.parse(text);
    } catch {
      return { ok: false, error: 'Format berkas cadangan tidak dikenali (bukan JSON, GZIP, atau .enc).' };
    }
    if (parsed?.format === 'alhawari-encrypted-backup-v1') {
      const cleanPass = String(passphrase || '').trim();
      if (!cleanPass) {
        return { ok: false, error: 'Berkas cadangan terenkripsi. Masukkan kata sandi cadangan terlebih dahulu.' };
      }
      if (!crypto?.subtle) {
        return { ok: false, error: 'Web Crypto API tidak tersedia di browser ini.' };
      }
      try {
        const salt = base64ToUint8(parsed.saltB64);
        const iv = base64ToUint8(parsed.ivB64);
        const cipherBytes = base64ToUint8(parsed.cipherB64);
        const key = await deriveBackupAesKey(cleanPass, salt);
        const plainBuf = await crypto.subtle.decrypt({ name: 'AES-GCM', iv }, key, cipherBytes);
        gzipB64 = uint8ToBase64(new Uint8Array(plainBuf));
      } catch {
        return { ok: false, error: 'Kata sandi cadangan salah atau file terenkripsi rusak.' };
      }
    } else if (parsed?.format === 'alhawari-cloud-backup-v1') {
      const gzRes = await compressJsonToGzipBase64(parsed);
      if (gzRes.gzipB64) gzipB64 = gzRes.gzipB64;
      else directBackupObj = parsed;
    } else {
      return { ok: false, error: 'Berkas ini bukan cadangan valid sistem Persuratan Al-Hawari.' };
    }
  }

  let body;
  if (gzipB64) {
    const chunked = await uploadIncomingBase64InChunks(gzipB64, onProgress);
    if (chunked.ok === false) return chunked;
    body = chunked.uploadId
      ? {
          backupUploadId: chunked.uploadId,
          backupTotalChunks: chunked.totalChunks,
          backupEncoding: 'gzip_b64'
        }
      : {
          compressedBackupGzipB64: chunked.directFileBase64,
          backupEncoding: 'gzip_b64'
        };
  } else {
    body = { backup: directBackupObj };
  }

  onProgress?.({ percent: 92, label: 'Memulihkan seluruh data ke server cloud...' });
  const res = await requestWorkspace('restore_backup', {
    method: 'POST',
    body,
    timeoutMs: 45000
  });
  return res || { ok: false, error: 'Tidak ada respons dari server.' };
}

export async function saveStudentCaseCloud(caseItem, { unitId = '' } = {}) {
  return requestWorkspace('save_student_case', {
    method: 'POST',
    body: { caseItem },
    unitId: unitId || caseItem?.unitId || '',
    timeoutMs: 25000
  });
}

export async function deleteStudentCaseCloud(caseId, { unitId = '' } = {}) {
  return requestWorkspace('delete_student_case', {
    method: 'POST',
    body: { caseId, unitId },
    unitId,
    timeoutMs: 20000
  });
}
