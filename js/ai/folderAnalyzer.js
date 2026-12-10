/**
 * folderAnalyzer.js - Ekstraktor & Penyusun Konteks Analisa Folder Lokal & Gudang Dokumen
 * Mendukung pembacaan massal folder lokal (<input webkitdirectory>) dan folder pada Gudang Dokumen,
 * lalu mengalokasikan konteks sintesis secara adil agar AI dapat menganalisa seluruh berkas menjadi laporan lengkap.
 */

import { extractDocumentForAiAnalysis } from './documentOcr.js';
import { base64ToUint8Array, formatGeneralDocSize } from '../letters/generalDocs.js';

const SYSTEM_JUNK_BASENAMES = new Set([
  '.ds_store',
  'thumbs.db',
  'desktop.ini',
  '.gitkeep',
  '.npmignore'
]);

export function isIgnoredSystemFile(fileOrPath = '') {
  const raw = typeof fileOrPath === 'string'
    ? fileOrPath
    : (fileOrPath?.webkitRelativePath || fileOrPath?.relativePath || fileOrPath?.name || '');
  const normalized = String(raw || '').replace(/\\/g, '/').trim();
  if (!normalized) return true;
  const parts = normalized.split('/').filter(Boolean);
  const baseName = (parts[parts.length - 1] || '').toLowerCase();
  if (!baseName) return true;
  if (SYSTEM_JUNK_BASENAMES.has(baseName)) return true;
  if (baseName.startsWith('~$') || baseName.startsWith('._')) return true;
  if (parts.some((seg) => seg === 'node_modules' || seg === '.git' || seg === '__MACOSX')) {
    return true;
  }
  return false;
}

function buildFilesTreeSummary(filesMeta = [], maxLines = 60) {
  const lines = [];
  for (const item of filesMeta.slice(0, maxLines)) {
    const rel = item.relativePath || item.name || 'berkas';
    const metaTag = `[${String(item.kind || 'file').toUpperCase()}, ${item.sizeKb || 1} KB${item.pageCount > 1 ? `, ${item.pageCount} hal` : ''}]`;
    lines.push(`- ${rel} ${metaTag}${item.summaryLabel ? ` — ${item.summaryLabel}` : ''}`);
  }
  if (filesMeta.length > maxLines) {
    lines.push(`- ... (${filesMeta.length - maxLines} berkas tambahan lainnya)`);
  }
  return lines;
}

function summarizeByKind(filesMeta = []) {
  const byKind = {};
  for (const f of filesMeta) {
    const k = String(f.kind || 'unknown');
    byKind[k] = (byKind[k] || 0) + 1;
  }
  return byKind;
}

/**
 * Mengekstrak berkas dari pilihan folder lokal (<input webkitdirectory>) menjadi attachments + folderManifest.
 */
export async function extractLocalFolderFiles(fileList, {
  maxFiles = 40,
  onProgress = null
} = {}) {
  const allFiles = Array.from(fileList || []).filter((f) => f && !isIgnoredSystemFile(f));
  const totalFiles = allFiles.length;
  const targetFiles = allFiles.slice(0, Math.max(1, maxFiles));
  const skippedCount = Math.max(0, totalFiles - targetFiles.length);

  let inferredFolderName = 'Folder Lokal';
  const firstRel = String(targetFiles[0]?.webkitRelativePath || targetFiles[0]?.relativePath || '').replace(/\\/g, '/');
  if (firstRel.includes('/')) {
    inferredFolderName = firstRel.split('/')[0] || inferredFolderName;
  }

  const attachments = [];
  const filesMeta = [];

  for (let i = 0; i < targetFiles.length; i++) {
    const file = targetFiles[i];
    const relPath = String(file?.webkitRelativePath || file?.relativePath || file?.name || `berkas_${i + 1}`).replace(/\\/g, '/');
    onProgress?.({
      phase: 'extract_folder',
      current: i + 1,
      total: targetFiles.length,
      percent: Math.round(((i + 1) / Math.max(1, targetFiles.length)) * 100),
      label: `Membaca berkas (${i + 1}/${targetFiles.length}): ${file.name || relPath}`
    });

    try {
      const extracted = await extractDocumentForAiAnalysis(file, {
        fileName: file.name || relPath,
        mimeType: file.type || ''
      });
      const enriched = {
        ...extracted,
        relativePath: relPath,
        folderPath: relPath.includes('/') ? relPath.slice(0, relPath.lastIndexOf('/')) : ''
      };
      attachments.push(enriched);
      filesMeta.push({
        id: enriched.id,
        name: enriched.name,
        relativePath: relPath,
        kind: enriched.kind,
        sizeKb: enriched.sizeKb,
        pageCount: enriched.pageCount || 1,
        extractionMethod: enriched.extractionMethod,
        summaryLabel: enriched.summaryLabel,
        needsOcr: Boolean(enriched.needsOcr),
        hasText: Boolean(String(enriched.extractedText || '').trim())
      });
    } catch (err) {
      const sizeKb = Math.max(1, Math.round((Number(file?.size) || 0) / 1024));
      const fallback = {
        id: `att-${Date.now()}-${i}`,
        name: file?.name || relPath,
        relativePath: relPath,
        mimeType: file?.type || 'application/octet-stream',
        sizeKb,
        kind: 'unknown',
        pageCount: 1,
        extractionMethod: 'error_fallback',
        needsOcr: false,
        extractedText: `[Gagal membaca konten biner: ${err?.message || 'format tidak terbaca'}. Path: ${relPath}]`,
        ocrText: '',
        ocrImages: [],
        base64Data: '',
        previewDataUrl: '',
        summaryLabel: `Gagal baca (${err?.message || 'error'})`
      };
      attachments.push(fallback);
      filesMeta.push({
        id: fallback.id,
        name: fallback.name,
        relativePath: relPath,
        kind: 'unknown',
        sizeKb,
        pageCount: 1,
        extractionMethod: 'error_fallback',
        summaryLabel: fallback.summaryLabel,
        needsOcr: false,
        hasText: false
      });
    }
  }

  const folderManifest = {
    source: 'local_folder',
    folderName: inferredFolderName,
    totalFiles,
    extractedCount: attachments.length,
    skippedCount,
    byKind: summarizeByKind(filesMeta),
    treeLines: buildFilesTreeSummary(filesMeta),
    filesMeta
  };

  return { attachments, folderManifest };
}

/**
 * Mendeteksi apakah pesan pengguna menyebut nama folder di Gudang Dokumen atau meminta analisa seluruh Gudang Dokumen.
 */
export function detectVaultFolderMentionInPrompt(userMessage = '', generalDocs = []) {
  const msg = String(userMessage || '').trim();
  const lower = msg.toLowerCase();
  if (!msg) return null;

  const uniqueFolders = [...new Set(
    (Array.isArray(generalDocs) ? generalDocs : [])
      .map((d) => String(d?.folder || d?.category || '').trim())
      .filter(Boolean)
  )].sort((a, b) => b.length - a.length);

  // Cek kecocokan eksplisit nama folder pada prompt
  for (const folderName of uniqueFolders) {
    const escaped = folderName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const folderRe = new RegExp(`(?:\\bfolder\\s+)?\\b${escaped}\\b`, 'i');
    if (folderRe.test(msg)) {
      const mentionsFolderOrVault = /\b(folder|direktori|berkas|file|dokumen|gudang|analisa|analisis|laporan|rangkum)\b/i.test(lower);
      if (mentionsFolderOrVault || folderName.length >= 4) {
        return folderName;
      }
    }
  }

  // Cek permintaan umum terhadap seluruh Gudang Dokumen
  if (/\b(semua\s+(?:file|berkas|dokumen)\s+(?:di\s+)?gudang|seluruh\s+(?:isi\s+)?gudang\s+dokumen|gudang\s+dokumen\s+massal|analisa\s+gudang\s+dokumen)\b/i.test(lower)) {
    return '__ALL__';
  }

  return null;
}

/**
 * Memuat seluruh berkas dalam suatu folder Gudang Dokumen (atau seluruh gudang) beserta fallback metadata bila biner belum tersedia.
 */
export async function loadVaultFolderAttachments(folderName, {
  storeRef,
  fetchCloudFileFn = null,
  maxFiles = 25,
  onProgress = null
} = {}) {
  const allDocs = Array.isArray(storeRef?.getGeneralDocuments?.()) ? storeRef.getGeneralDocuments() : [];
  const isAll = !folderName || folderName === '__ALL__';
  const normalizedTarget = String(folderName || '').trim().toLowerCase();

  const matchingDocs = isAll
    ? allDocs
    : allDocs.filter((d) => {
        const f = String(d?.folder || '').trim().toLowerCase();
        const cat = String(d?.category || '').trim().toLowerCase();
        return f === normalizedTarget || cat === normalizedTarget;
      });

  const totalFiles = matchingDocs.length;
  const targetDocs = matchingDocs.slice(0, Math.max(1, maxFiles));
  const skippedCount = Math.max(0, totalFiles - targetDocs.length);

  const attachments = [];
  const filesMeta = [];

  for (let i = 0; i < targetDocs.length; i++) {
    const doc = targetDocs[i];
    const displayName = doc.fileName || `${doc.title || 'dokumen'}.pdf`;
    const folderLabel = doc.folder || doc.category || 'Umum';
    const relPath = `${folderLabel}/${displayName}`;
    const metaLines = [
      `Judul Arsip: ${doc.title || displayName}`,
      doc.kodeDokumen ? `Kode Dokumen: ${doc.kodeDokumen}` : '',
      `Folder/Kategori: ${folderLabel}${doc.category && doc.category !== folderLabel ? ` / ${doc.category}` : ''}`,
      doc.sizeBytes ? `Ukuran: ${formatGeneralDocSize(doc.sizeBytes)}` : '',
      doc.uploadedAt ? `Tanggal Unggah: ${doc.uploadedAt}` : '',
      Array.isArray(doc.tags) && doc.tags.length > 0 ? `Tag: ${doc.tags.join(', ')}` : '',
      doc.notes ? `Catatan: ${doc.notes}` : ''
    ].filter(Boolean).join('\n');

    onProgress?.({
      phase: 'extract_vault',
      current: i + 1,
      total: targetDocs.length,
      percent: Math.round(((i + 1) / Math.max(1, targetDocs.length)) * 100),
      label: `Memuat berkas Gudang (${i + 1}/${targetDocs.length}): ${displayName}`
    });

    let fileRec = null;
    try {
      fileRec = await storeRef?.getGeneralDocFileLocal?.(doc.id);
    } catch (_) {
      fileRec = null;
    }
    if (!fileRec?.fileBase64 && typeof fetchCloudFileFn === 'function') {
      try {
        const cloudRes = await fetchCloudFileFn(doc.id);
        if (cloudRes?.ok && cloudRes?.fileBase64) {
          fileRec = cloudRes;
        }
      } catch (_) {
        // Fallback ke metadata arsip
      }
    }

    if (fileRec?.fileBase64) {
      try {
        const bytes = base64ToUint8Array(fileRec.fileBase64);
        const extracted = await extractDocumentForAiAnalysis(
          {
            name: displayName,
            type: fileRec.mimeType || doc.mimeType || 'application/octet-stream',
            size: bytes.byteLength,
            arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
          },
          {
            id: `vault-${doc.id}`,
            fileName: displayName,
            mimeType: fileRec.mimeType || doc.mimeType || ''
          }
        );
        const combinedText = [metaLines, extracted.extractedText].filter(Boolean).join('\n\n');
        const att = {
          ...extracted,
          id: `vault-${doc.id}`,
          relativePath: relPath,
          extractedText: combinedText,
          vaultDocId: doc.id
        };
        attachments.push(att);
        filesMeta.push({
          id: att.id,
          name: att.name,
          relativePath: relPath,
          kind: att.kind,
          sizeKb: att.sizeKb,
          pageCount: att.pageCount || 1,
          extractionMethod: att.extractionMethod,
          summaryLabel: att.summaryLabel,
          needsOcr: Boolean(att.needsOcr),
          hasText: Boolean(combinedText.trim())
        });
        continue;
      } catch (_) {
        // Jatuh ke metadata saja bila parsing biner gagal
      }
    }

    const metaSizeKb = Math.max(1, Math.round((Number(doc.sizeBytes) || 1024) / 1024));
    const metaOnlyAtt = {
      id: `vault-${doc.id}`,
      name: displayName,
      relativePath: relPath,
      mimeType: doc.mimeType || 'application/octet-stream',
      sizeKb: metaSizeKb,
      kind: doc.fileKind || 'unknown',
      pageCount: 1,
      extractionMethod: 'vault_metadata_only',
      needsOcr: false,
      extractedText: `${metaLines}\n[Konten biner belum tersimpan lokal/diunduh — gunakan metadata arsip di atas dalam inventarisasi folder.]`,
      ocrText: '',
      ocrImages: [],
      base64Data: '',
      previewDataUrl: '',
      summaryLabel: `Metadata Gudang (${metaSizeKb} KB)`,
      vaultDocId: doc.id
    };
    attachments.push(metaOnlyAtt);
    filesMeta.push({
      id: metaOnlyAtt.id,
      name: metaOnlyAtt.name,
      relativePath: relPath,
      kind: metaOnlyAtt.kind,
      sizeKb: metaSizeKb,
      pageCount: 1,
      extractionMethod: 'vault_metadata_only',
      summaryLabel: metaOnlyAtt.summaryLabel,
      needsOcr: false,
      hasText: true
    });
  }

  const folderManifest = {
    source: 'vault_folder',
    folderName: isAll ? 'Semua Gudang Dokumen' : folderName,
    totalFiles,
    extractedCount: attachments.length,
    skippedCount,
    byKind: summarizeByKind(filesMeta),
    treeLines: buildFilesTreeSummary(filesMeta),
    filesMeta
  };

  return { attachments, folderManifest };
}

/**
 * Menyusun konteks gabungan folder + semua berkas dengan pembagian anggaran karakter yang adil
 * (memprioritaskan file dalam `focusFileNames` bila sedang menulis bab tertentu).
 */
export function buildFolderSynthesisContext(attachments = [], folderManifest = null, {
  maxTotalChars = 64000,
  focusFileNames = null
} = {}) {
  const safeAtts = Array.isArray(attachments) ? attachments.filter(Boolean) : [];
  if (safeAtts.length === 0 && !folderManifest) return '';

  const parts = [];
  let usedChars = 0;

  if (folderManifest) {
    const kindDesc = Object.entries(folderManifest.byKind || {})
      .map(([k, v]) => `${k.toUpperCase()}: ${v}`)
      .join(', ');
    const manifestHeader = [
      `=== MANIFEST FOLDER (${folderManifest.source === 'vault_folder' ? 'Gudang Dokumen' : 'Folder Lokal'}): "${folderManifest.folderName || 'Folder'}" ===`,
      `Total Berkas Ditemukan: ${folderManifest.totalFiles ?? safeAtts.length} | Diproses: ${folderManifest.extractedCount ?? safeAtts.length}${folderManifest.skippedCount ? ` | Dilewati (batas): ${folderManifest.skippedCount}` : ''}`,
      kindDesc ? `Komposisi Jenis: ${kindDesc}` : '',
      'Daftar Berkas dalam Folder:',
      ...(folderManifest.treeLines || []).slice(0, 45)
    ].filter(Boolean).join('\n');
    parts.push(manifestHeader);
    usedChars += manifestHeader.length;
  }

  if (safeAtts.length === 0) return parts.join('\n\n');

  const focusSet = Array.isArray(focusFileNames) && focusFileNames.length > 0
    ? new Set(focusFileNames.map((n) => String(n || '').toLowerCase().trim()))
    : null;

  const remaining = Math.max(2000, maxTotalChars - usedChars);
  const weights = safeAtts.map((att) => {
    if (!focusSet) return 1;
    const nm = String(att.name || '').toLowerCase();
    const rel = String(att.relativePath || '').toLowerCase();
    return (focusSet.has(nm) || focusSet.has(rel) || [...focusSet].some((f) => rel.endsWith(f) || nm.includes(f)))
      ? 2.2
      : 0.65;
  });
  const totalWeight = weights.reduce((s, w) => s + w, 0) || safeAtts.length;

  for (let i = 0; i < safeAtts.length; i++) {
    const att = safeAtts[i];
    const share = Math.max(450, Math.floor((remaining * weights[i]) / totalWeight));
    const combinedText = [
      att.ocrText ? `[HASIL PINDAI OCR]\n${String(att.ocrText).trim()}` : '',
      att.extractedText ? `[TEKS TEREKSTRAK (${att.extractionMethod || att.kind || 'file'})]\n${String(att.extractedText).trim()}` : ''
    ].filter(Boolean).join('\n\n').trim();

    const header = `--- BERKAS ${i + 1}: ${att.relativePath || att.name || 'berkas'} (${att.kind || 'file'}, ${att.sizeKb || 1} KB, metode=${att.extractionMethod || 'raw'}) ---`;
    const bodyBudget = Math.max(200, share - header.length - 30);
    const snippet = combinedText
      ? (combinedText.length > bodyBudget
          ? `${combinedText.slice(0, bodyBudget)}\n... [ringkas; total ${combinedText.length} karakter]`
          : combinedText)
      : '[Konten biner gambar/scan tanpa teks datar]';

    parts.push(`${header}\n${snippet}`);
  }

  return parts.join('\n\n');
}
