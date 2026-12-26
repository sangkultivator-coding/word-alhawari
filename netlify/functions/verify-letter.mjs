/**
 * netlify/functions/verify-letter.mjs
 * Netlify Function + Netlify Blobs untuk registrasi, verifikasi publik QR Code,
 * dan pencabutan/pengesahan ulang Surat Keluar Resmi.
 */

import { getStore } from '@netlify/blobs';
import { sanitizeSignatureDataUrl } from '../../js/letters/signatureMedia.js';
import {
  authenticateRequest,
  computeVerificationSeal,
  defaultWorkspaceStoreFactory,
  resolveServerHmacSecret,
  verifyVerificationSeal
} from './_lib/workspaceStore.mjs';

const STORE_NAME = 'letter-verifications';
const VALID_ID_RE = /^[A-Za-z0-9_-]{6,80}$/;

export const config = {
  path: ['/verify-letter', '/verify-letter/:id']
};

function jsonResponse(payload, status = 200) {
  return new Response(JSON.stringify(payload), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store, max-age=0'
    }
  });
}

async function sha256Hex(value) {
  const bytes = new TextEncoder().encode(String(value || ''));
  const digest = await crypto.subtle.digest('SHA-256', bytes);
  return Array.from(new Uint8Array(digest))
    .map(b => b.toString(16).padStart(2, '0'))
    .join('');
}

function sanitizePublicRecord(record, sealCheck = null) {
  if (!record || typeof record !== 'object') return null;
  const { manageHash, signatureMac, ...publicData } = record;
  if (publicData.status === 'revoked') {
    delete publicData.signerSignatureImage;
  }
  if (sealCheck) {
    publicData.cryptoVerified = Boolean(sealCheck.cryptoVerified);
    publicData.integrityStatus = sealCheck.integrityStatus || (record.signatureMac ? 'verified' : 'legacy');
    if (sealCheck.docFingerprint) publicData.docFingerprint = sealCheck.docFingerprint;
  } else if (record.signatureMac) {
    publicData.cryptoVerified = true;
    publicData.integrityStatus = 'verified';
  }
  return publicData;
}

async function resolveOptionalSecret(context = {}, storeFactory = defaultBlobStoreFactory) {
  if (context?.hmacSecret) return String(context.hmacSecret);
  const canUseWsStore = typeof context?.wsStoreFactory === 'function' || storeFactory === defaultBlobStoreFactory;
  if (!canUseWsStore) return '';
  try {
    const wsStore = typeof context?.wsStoreFactory === 'function'
      ? context.wsStoreFactory()
      : defaultWorkspaceStoreFactory();
    return await resolveServerHmacSecret(wsStore, context?.env);
  } catch {
    return '';
  }
}

function defaultBlobStoreFactory() {
  return getStore({ name: STORE_NAME, consistency: 'strong' });
}

/**
 * Handler utama yang juga dapat diuji langsung pada unit test dengan store mock
 */
export async function handleVerifyRequest(req, context = {}, storeFactory = defaultBlobStoreFactory) {
  const method = (req.method || 'GET').toUpperCase();
  const url = new URL(req.url);
  const store = storeFactory();

  // Ekstrak ID dari param rute (/api/verify/:id) atau query string (?v= / ?id=)
  const paramId = (
    context?.params?.id ||
    url.searchParams.get('v') ||
    url.searchParams.get('id') ||
    ''
  ).trim();

  if (method === 'GET') {
    if (!paramId || !VALID_ID_RE.test(paramId)) {
      return jsonResponse({ ok: false, error: 'Kode verifikasi surat tidak valid.' }, 400);
    }

    const record = await store.get(paramId, { type: 'json' });
    if (!record) {
      return jsonResponse({ ok: false, status: 'not_found', error: 'Data pengesahan surat tidak ditemukan.' }, 404);
    }

    const secret = await resolveOptionalSecret(context, storeFactory);
    const sealCheck = verifyVerificationSeal(record, secret);
    const sanitized = sanitizePublicRecord(record, sealCheck);
    if (sanitized && sanitized.status === 'revoked') {
      delete sanitized.signerSignatureImage;
    } else if (sanitized && sanitized.status === 'sah' && sanitized.typeCode !== 'SERT' && !sanitized.signerSignatureImage && sanitized.signerRole !== 'tata_usaha') {
      try {
        const [{ defaultWorkspaceStoreFactory, getUnitBlob, BLOB_KEYS }, { sanitizeSignatureDataUrl }, { resolveSchoolProfileForUnit }] = await Promise.all([
          import('./_lib/workspaceStore.mjs'),
          import('../../js/letters/signatureMedia.js'),
          import('../../js/letters/schoolProfile.js')
        ]);
        const unitId = sanitized.unitId === 'smp' || /\bsmp\b|SMPITA|Yangyang\s*Budiman|20279898/i.test(`${sanitized.schoolName || ''} ${sanitized.nomorSurat || ''} ${sanitized.principalName || ''}`) ? 'smp' : 'smk';
        const wsStore = typeof context?.wsStoreFactory === 'function' ? context.wsStoreFactory() : defaultWorkspaceStoreFactory();
        const [wsUnitProfile, wsUnifiedProfile] = await Promise.all([
          wsStore ? getUnitBlob(wsStore, unitId, BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' }) : null,
          (wsStore && unitId === 'smp') ? getUnitBlob(wsStore, 'smk', BLOB_KEYS.SCHOOL_PROFILE, { type: 'json' }) : null
        ]);
        const resolvedSmpFromUnified = unitId === 'smp' && wsUnifiedProfile
          ? resolveSchoolProfileForUnit('smp', wsUnifiedProfile)
          : null;
        const resolvedUnit = resolveSchoolProfileForUnit(unitId, wsUnitProfile || resolvedSmpFromUnified || null);
        const sigImg = sanitizeSignatureDataUrl(
          wsUnitProfile?.principalSignatureImage ||
          resolvedUnit?.principalSignatureImage ||
          resolvedSmpFromUnified?.principalSignatureImage ||
          ''
        );
        if (sigImg) sanitized.signerSignatureImage = sigImg;
        if (!sanitized.principalName && (wsUnitProfile?.principalName || resolvedUnit?.principalName)) {
          sanitized.principalName = wsUnitProfile?.principalName || resolvedUnit?.principalName;
        }
      } catch {}
    }

    return jsonResponse({ ok: true, verification: sanitized }, 200);
  }

  if (method === 'POST') {
    // Wajibkan sesi autentikasi server pada produksi/dev agar pihak luar tidak dapat memalsukan catatan QR
    const enforceAuth = Boolean(context?.requireAuth) || storeFactory === defaultBlobStoreFactory;
    let authUser = null;
    if (enforceAuth) {
      try {
        const wsStore = typeof context?.wsStoreFactory === 'function'
          ? context.wsStoreFactory()
          : defaultWorkspaceStoreFactory();
        authUser = await authenticateRequest(req, wsStore, context?.env);
      } catch {
        authUser = null;
      }
      if (!authUser) {
        return jsonResponse({
          ok: false,
          error: 'Otorisasi diperlukan. Silakan login resmi terlebih dahulu untuk mendaftarkan Barcode QR.'
        }, 401);
      }
    }

    const secret = await resolveOptionalSecret(context, storeFactory);

    let body;
    try {
      body = await req.json();
    } catch {
      return jsonResponse({ ok: false, error: 'Payload JSON tidak valid.' }, 400);
    }

    const buildVerifiedRecord = async (item) => {
      const vId = String(item?.verificationId || '').trim();
      const mToken = String(item?.manageToken || '').trim();
      if (!VALID_ID_RE.test(vId) || mToken.length < 12) {
        return { error: 'ID verifikasi atau token pengelolaan tidak valid.' };
      }

      const nowIso = new Date().toISOString();
      const manageHash = await sha256Hex(mToken);

      const signerRole = String(item.signerRole || 'kepala_sekolah').slice(0, 40);
      const schoolName = String(item.schoolName || 'SMK IT AL-HAWARI').slice(0, 160);
      const unitId = item.unitId === 'smp' || /\bsmp\b/i.test(schoolName) ? 'smp' : 'smk';
      const normalizedTypeCode = String(item.typeCode || 'DINAS').toUpperCase().slice(0, 20);
      const rawSig = (signerRole === 'tata_usaha' || normalizedTypeCode === 'SERT') ? '' : (item.signerSignatureImage || '');

      const baseRec = {
        verificationId: vId,
        unitId,
        status: 'sah',
        sequenceNumber: Number(item.sequenceNumber) || 0,
        year: String(item.year || ''),
        typeCode: String(item.typeCode || 'DINAS').toUpperCase().slice(0, 20),
        typeLabel: String(item.typeLabel || 'Surat Dinas Sekolah').slice(0, 120),
        nomorSurat: String(item.nomorSurat || '-').slice(0, 120),
        title: String(item.title || 'SURAT DINAS').slice(0, 180),
        perihal: String(item.perihal || item.title || '-').slice(0, 220),
        recipientName: String(item.recipientName || '-').slice(0, 180),
        tanggalSurat: String(item.tanggalSurat || '-').slice(0, 80),
        schoolName,
        schoolNpsn: String(item.schoolNpsn || '').slice(0, 40),
        schoolAddress: String(item.schoolAddress || '').slice(0, 240),
        signerRole,
        signerTitle: String(item.signerTitle || 'Kepala Sekolah').slice(0, 120),
        signerName: String(item.signerName || 'Kepala Sekolah').slice(0, 140),
        principalName: String(item.principalName || '').slice(0, 140),
        signerNip: String(item.signerNip || '-').slice(0, 60),
        signerSignatureImage: sanitizeSignatureDataUrl(rawSig),
        verificationStatement: String(item.verificationStatement || '').slice(0, 400),
        details: Array.isArray(item.details)
          ? item.details.slice(0, 14).map(d => ({
              label: String(d?.label || '').slice(0, 80),
              value: String(d?.value || '').slice(0, 200)
            }))
          : [],
        summary: String(item.summary || '').slice(0, 320),
        issuedAt: nowIso,
        updatedAt: nowIso,
        revokedAt: null,
        revokedReason: '',
        ...(authUser?.username ? { authorizedByUser: authUser.username, authorizedByRole: authUser.role || '' } : {}),
        manageHash
      };
      const { docFingerprint, signatureMac } = computeVerificationSeal(baseRec, secret);
      return {
        record: {
          ...baseRec,
          docFingerprint,
          ...(signatureMac ? { signatureMac } : {})
        }
      };
    };

    if (Array.isArray(body?.items)) {
      const items = body.items.slice(0, 100);
      if (items.length === 0) {
        return jsonResponse({ ok: false, error: 'Daftar batch verifikasi kosong.' }, 400);
      }
      const prepared = await Promise.all(items.map(buildVerifiedRecord));
      const validRecords = prepared.filter(p => p.record).map(p => p.record);
      if (validRecords.length === 0) {
        return jsonResponse({ ok: false, error: prepared[0]?.error || 'Payload batch tidak valid.' }, 400);
      }
      await Promise.all(validRecords.map(rec => store.setJSON(rec.verificationId, rec, { onlyIfNew: true })));
      return jsonResponse({
        ok: true,
        count: validRecords.length,
        items: validRecords.map(sanitizePublicRecord)
      }, 201);
    }

    const built = await buildVerifiedRecord(body);
    if (built.error) {
      return jsonResponse({ ok: false, error: built.error }, 400);
    }

    const writeResult = await store.setJSON(built.record.verificationId, built.record, { onlyIfNew: true });
    if (writeResult && writeResult.modified === false) {
      return jsonResponse({ ok: false, error: 'Kode verifikasi sudah terdaftar sebelumnya.' }, 409);
    }

    return jsonResponse({ ok: true, verification: sanitizePublicRecord(built.record) }, 201);
  }

  if (method === 'PATCH') {
    let body;
    try {
      body = await req.json();
    } catch {
      return jsonResponse({ ok: false, error: 'Payload JSON tidak valid.' }, 400);
    }

    const verificationId = String(body?.verificationId || paramId || '').trim();
    const manageToken = String(body?.manageToken || '').trim();
    const nextStatus = body?.status === 'revoked' ? 'revoked' : (body?.status === 'sah' ? 'sah' : '');

    if (!VALID_ID_RE.test(verificationId) || !manageToken || !nextStatus) {
      return jsonResponse({ ok: false, error: 'Parameter pembaruan status verifikasi tidak lengkap.' }, 400);
    }

    const existing = await store.get(verificationId, { type: 'json' });
    if (!existing) {
      return jsonResponse({ ok: false, error: 'Data pengesahan surat tidak ditemukan di server.' }, 404);
    }

    const incomingHash = await sha256Hex(manageToken);
    if (!existing.manageHash || incomingHash !== existing.manageHash) {
      return jsonResponse({ ok: false, error: 'Token otorisasi tidak cocok. Perubahan ditolak.' }, 403);
    }

    const nowIso = new Date().toISOString();
    const updated = {
      ...existing,
      status: nextStatus,
      updatedAt: nowIso,
      revokedAt: nextStatus === 'revoked' ? nowIso : null,
      revokedReason: nextStatus === 'revoked'
        ? String(body.reason || 'Dibatalkan / dicabut oleh admin persuratan sekolah.').slice(0, 220)
        : ''
    };

    await store.setJSON(verificationId, updated);
    return jsonResponse({ ok: true, verification: sanitizePublicRecord(updated) }, 200);
  }

  return jsonResponse({ ok: false, error: `Metode ${method} tidak didukung.` }, 405);
}

export default async function handler(req, context) {
  try {
    return await handleVerifyRequest(req, { ...(context || {}), requireAuth: true });
  } catch (err) {
    console.error('[verify-letter] Error:', err);
    return jsonResponse({ ok: false, error: 'Terjadi gangguan pada layanan verifikasi surat.' }, 500);
  }
}
