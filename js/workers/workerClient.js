/**
 * workerClient.js - Orkestrator Dedicated Web Worker (docWorker.js) dengan:
 * - Zero-copy Transferable ArrayBuffer
 * - Pembatalan cepat (AbortSignal -> terminate & respawn worker)
 * - Pre-rasterisasi otomatis SVG Kop Surat sekali saja di main thread sebelum masuk Worker
 * - Fallback otomatis dan transparan ke main thread di Node.js atau browser tanpa Module Worker
 */

import { renderDocModelToVectorPdf, renderBatchDocModelsToVectorPdf } from '../utils/vectorPdfEngine.js';
import { renderDocx } from '../docx/render.js';
import { createZipPackage } from '../utils/zip.js';
import { parseSpreadsheetInput } from '../letters/mailMerge.js';
import {
  prepareDocModelForDocxExport,
  prepareDocModelForVectorPdfWorker,
  rasterizeImageForVectorPdf
} from '../letters/imageMedia.js';

let workerInstance = null;
let workerUnavailable = false;
let reqSeq = 0;
const pendingRequests = new Map();

function createAbortError(message = 'Proses dibatalkan oleh pengguna.') {
  const err = new Error(message);
  err.name = 'AbortError';
  return err;
}

export function isDocWorkerSupported() {
  return !workerUnavailable && typeof Worker === 'function' && typeof window !== 'undefined';
}

export function terminateDocWorker(reason = 'Worker dihentikan.') {
  if (workerInstance) {
    try { workerInstance.terminate(); } catch {}
    workerInstance = null;
  }
  for (const [, pending] of pendingRequests.entries()) {
    pending.abortCleanup?.();
    pending.reject(createAbortError(reason));
  }
  pendingRequests.clear();
}

function getOrCreateWorker() {
  if (!isDocWorkerSupported()) return null;
  if (workerInstance) return workerInstance;
  try {
    const workerUrl = new URL('./docWorker.js', import.meta.url);
    const w = new Worker(workerUrl, { type: 'module', name: 'ai-docbuilder-worker' });
    w.addEventListener('message', (event) => {
      const msg = event?.data || {};
      const pending = pendingRequests.get(msg.id);
      if (!pending) return;
      if (msg.type === 'progress') {
        try {
          pending.onProgress?.({
            done: msg.done,
            total: msg.total,
            stage: msg.stage,
            detail: msg.detail
          });
        } catch {}
        return;
      }
      pendingRequests.delete(msg.id);
      pending.abortCleanup?.();
      if (msg.type === 'error') {
        pending.reject(new Error(msg.message || 'Background worker error.'));
      } else {
        pending.resolve(msg.data);
      }
    });
    w.addEventListener('error', (err) => {
      const message = err?.message || 'Worker gagal dijalankan.';
      try { w.terminate(); } catch {}
      if (workerInstance === w) workerInstance = null;
      workerUnavailable = true;
      for (const [, pending] of pendingRequests.entries()) {
        pending.abortCleanup?.();
        const bootErr = new Error(message);
        bootErr.code = 'WORKER_BOOT_FAILED';
        pending.reject(bootErr);
      }
      pendingRequests.clear();
    });
    workerInstance = w;
    return w;
  } catch {
    workerUnavailable = true;
    return null;
  }
}

function callWorker(task, payload, { transfer = [], onProgress = null, signal = null } = {}) {
  if (signal?.aborted) {
    return Promise.reject(createAbortError());
  }
  const w = getOrCreateWorker();
  if (!w) {
    const err = new Error('Web Worker tidak tersedia.');
    err.code = 'WORKER_UNAVAILABLE';
    return Promise.reject(err);
  }
  const id = `dw-${++reqSeq}-${Date.now()}`;
  return new Promise((resolve, reject) => {
    let abortCleanup = null;
    if (signal) {
      const onAbort = () => {
        if (!pendingRequests.has(id)) return;
        pendingRequests.delete(id);
        terminateDocWorker('Proses dibatalkan oleh pengguna.');
        reject(createAbortError());
      };
      signal.addEventListener('abort', onAbort, { once: true });
      abortCleanup = () => {
        try { signal.removeEventListener('abort', onAbort); } catch {}
      };
    }
    pendingRequests.set(id, { resolve, reject, onProgress, abortCleanup });
    try {
      w.postMessage({ id, task, payload }, transfer);
    } catch (postErr) {
      pendingRequests.delete(id);
      abortCleanup?.();
      reject(postErr);
    }
  });
}

/**
 * Menyiapkan daftar entries PDF agar seluruh gambar SVG (mis. Kop Surat bawaan)
 * dikonversi menjadi PNG raster sekali saja di main thread (cache hit di dokumen berikutnya)
 * sebelum dikirim ke Web Worker.
 */
export async function preRasterizeEntriesForWorker(entries = []) {
  if (!Array.isArray(entries) || entries.length === 0) return [];
  if (typeof document === 'undefined') return entries;

  const out = [];
  for (const entry of entries) {
    if (!entry || !entry.docModel) {
      out.push(entry);
      continue;
    }
    const preparedModel = await prepareDocModelForVectorPdfWorker(entry.docModel);
    let nextOptions = entry.options ? { ...entry.options } : {};
    if (nextOptions.schoolProfile && typeof nextOptions.schoolProfile === 'object') {
      const nextProf = { ...nextOptions.schoolProfile };
      if (nextProf.kopImage) {
        nextProf.kopImage = await rasterizeImageForVectorPdf(nextProf.kopImage, { preserveAlpha: false, widthPx: 1800, heightPx: 360 });
      }
      if (nextProf.principalSignatureImage) {
        nextProf.principalSignatureImage = await rasterizeImageForVectorPdf(nextProf.principalSignatureImage, { preserveAlpha: true, widthPx: 900, heightPx: 450 });
      }
      if (nextProf.adminFinanceSignatureImage) {
        nextProf.adminFinanceSignatureImage = await rasterizeImageForVectorPdf(nextProf.adminFinanceSignatureImage, { preserveAlpha: true, widthPx: 900, heightPx: 450 });
      }
      nextOptions.schoolProfile = nextProf;
    }
    if (nextOptions.qrDataUrl && !/^data:image\/(?:png|jpe?g);base64,/i.test(String(nextOptions.qrDataUrl))) {
      nextOptions.qrDataUrl = await rasterizeImageForVectorPdf(nextOptions.qrDataUrl, { preserveAlpha: false, widthPx: 600, heightPx: 600 });
    }
    out.push({
      ...entry,
      docModel: preparedModel,
      options: nextOptions
    });
  }
  return out;
}

/**
 * Menjalankan ekspor PDF Vektor Murni massal (Mail Merge) di Dedicated Web Worker.
 * Otomatis jatuh ke main thread bila Worker tidak didukung (mis. Node.js unit test).
 */
export async function runBatchVectorPdfInWorker({ entries = [], onProgress = null, signal = null } = {}) {
  if (signal?.aborted) throw createAbortError();
  const preparedEntries = await preRasterizeEntriesForWorker(entries);
  if (signal?.aborted) throw createAbortError();

  if (isDocWorkerSupported()) {
    try {
      const res = await callWorker('batch_vector_pdf', { entries: preparedEntries }, { onProgress, signal });
      const bytes = new Uint8Array(res.buffer);
      const blob = typeof Blob !== 'undefined' ? new Blob([bytes], { type: 'application/pdf' }) : null;
      return {
        bytes,
        blob,
        pageCount: res.pageCount,
        sizeBytes: res.sizeBytes || bytes.byteLength,
        usedWorker: true
      };
    } catch (err) {
      if (err?.name === 'AbortError') throw err;
      if (err?.code !== 'WORKER_UNAVAILABLE' && err?.code !== 'WORKER_BOOT_FAILED') {
        // Fallback aman ke main thread jika worker gagal tak terduga
        workerUnavailable = true;
      }
    }
  }

  // Fallback main thread (Node.js / browser tanpa Module Worker)
  const fallbackRes = await renderBatchDocModelsToVectorPdf(preparedEntries, {
    outputType: 'uint8array',
    onProgress: (info) => {
      if (signal?.aborted) throw createAbortError();
      onProgress?.({
        done: info.done,
        total: info.total,
        stage: info.done >= info.total ? 'finalize' : 'render',
        detail: `Menyusun PDF Vektor ${info.done} dari ${info.total} surat...`
      });
    }
  });
  if (signal?.aborted) throw createAbortError();
  const blob = typeof Blob !== 'undefined' ? new Blob([fallbackRes.bytes], { type: 'application/pdf' }) : null;
  return {
    bytes: fallbackRes.bytes,
    blob,
    pageCount: fallbackRes.pageCount,
    sizeBytes: fallbackRes.sizeBytes,
    usedWorker: false
  };
}

/**
 * Merender 1 berkas Word (.docx) gabungan skala besar di Dedicated Web Worker.
 */
export async function runRenderDocxInWorker({ docModel, signal = null } = {}) {
  if (signal?.aborted) throw createAbortError();
  const prepared = await prepareDocModelForDocxExport(docModel);
  if (signal?.aborted) throw createAbortError();

  if (isDocWorkerSupported()) {
    try {
      const res = await callWorker('render_docx', { docModel: prepared }, { signal });
      const bytes = new Uint8Array(res.buffer);
      const blob = typeof Blob !== 'undefined'
        ? new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })
        : null;
      return { bytes, blob, sizeBytes: bytes.byteLength, usedWorker: true };
    } catch (err) {
      if (err?.name === 'AbortError') throw err;
      workerUnavailable = true;
    }
  }

  const bytes = await renderDocx(prepared, 'uint8array');
  const blob = typeof Blob !== 'undefined'
    ? new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })
    : null;
  return { bytes, blob, sizeBytes: bytes.byteLength, usedWorker: false };
}

/**
 * Merender banyak file Word (.docx) terpisah lalu mengompresinya ke 1 paket .zip di Dedicated Web Worker.
 */
export async function runBatchDocxZipInWorker({ items = [], onProgress = null, signal = null } = {}) {
  if (signal?.aborted) throw createAbortError();
  const preparedItems = [];
  for (let i = 0; i < items.length; i++) {
    if (signal?.aborted) throw createAbortError();
    const item = items[i];
    preparedItems.push({
      fileName: item.fileName,
      docModel: await prepareDocModelForDocxExport(item.docModel)
    });
  }

  if (isDocWorkerSupported()) {
    try {
      const res = await callWorker('batch_docx_zip', { items: preparedItems }, { onProgress, signal });
      const bytes = new Uint8Array(res.buffer);
      const blob = typeof Blob !== 'undefined' ? new Blob([bytes], { type: 'application/zip' }) : null;
      return {
        bytes,
        blob,
        fileCount: res.fileCount || preparedItems.length,
        sizeBytes: bytes.byteLength,
        usedWorker: true
      };
    } catch (err) {
      if (err?.name === 'AbortError') throw err;
      workerUnavailable = true;
    }
  }

  // Fallback main thread
  const zipFiles = {};
  const total = preparedItems.length;
  for (let i = 0; i < total; i++) {
    if (signal?.aborted) throw createAbortError();
    const item = preparedItems[i];
    zipFiles[item.fileName] = await renderDocx(item.docModel, 'uint8array');
    if (i === 0 || i % 3 === 2 || i === total - 1) {
      onProgress?.({ done: i + 1, total, stage: 'render', detail: `Menyusun berkas Word ${i + 1} dari ${total}...` });
    }
  }
  onProgress?.({ done: total, total, stage: 'compress', detail: 'Mengompresi arsip ZIP...' });
  const bytes = await createZipPackage(zipFiles, 'uint8array');
  const blob = typeof Blob !== 'undefined' ? new Blob([bytes], { type: 'application/zip' }) : null;
  return {
    bytes,
    blob,
    fileCount: total,
    sizeBytes: bytes.byteLength,
    usedWorker: false
  };
}

/**
 * Merender banyak file PDF Vektor terpisah per penerima lalu mengompresinya ke 1 paket .zip di Dedicated Web Worker.
 */
export async function runBatchPdfZipInWorker({ items = [], onProgress = null, signal = null } = {}) {
  if (signal?.aborted) throw createAbortError();
  const preparedEntries = await preRasterizeEntriesForWorker(items);
  if (signal?.aborted) throw createAbortError();

  if (isDocWorkerSupported()) {
    try {
      const res = await callWorker('batch_pdf_zip', { items: preparedEntries }, { onProgress, signal });
      const bytes = new Uint8Array(res.buffer);
      const blob = typeof Blob !== 'undefined' ? new Blob([bytes], { type: 'application/zip' }) : null;
      return {
        bytes,
        blob,
        fileCount: res.fileCount || preparedEntries.length,
        totalPages: res.totalPages || preparedEntries.length,
        sizeBytes: bytes.byteLength,
        usedWorker: true
      };
    } catch (err) {
      if (err?.name === 'AbortError') throw err;
      workerUnavailable = true;
    }
  }

  // Fallback main thread (Node.js / browser tanpa Module Worker)
  const zipFiles = {};
  const total = preparedEntries.length;
  let totalPages = 0;
  for (let i = 0; i < total; i++) {
    if (signal?.aborted) throw createAbortError();
    const item = preparedEntries[i];
    const pdfRes = await renderDocModelToVectorPdf(item.docModel, {
      ...(item.options || {}),
      outputType: 'uint8array'
    });
    zipFiles[item.fileName || `Surat_${i + 1}.pdf`] = pdfRes.bytes;
    totalPages += pdfRes.pageCount || 1;
    if (i === 0 || i % 3 === 2 || i === total - 1) {
      onProgress?.({ done: i + 1, total, stage: 'render', detail: `Menyusun PDF Vektor ${i + 1} dari ${total}...` });
    }
  }
  onProgress?.({ done: total, total, stage: 'compress', detail: 'Mengompresi arsip ZIP PDF...' });
  const bytes = await createZipPackage(zipFiles, 'uint8array');
  const blob = typeof Blob !== 'undefined' ? new Blob([bytes], { type: 'application/zip' }) : null;
  return {
    bytes,
    blob,
    fileCount: total,
    totalPages,
    sizeBytes: bytes.byteLength,
    usedWorker: false
  };
}

/**
 * Parsing file spreadsheet Excel (.xlsx) / CSV / TSV di Dedicated Web Worker.
 * Menerima objek `File`/`Blob`, string `text`, atau `ArrayBuffer`/`Uint8Array`.
 */
export async function runParseSpreadsheetInWorker({ file = null, fileName = '', text = null, buffer = null, signal = null } = {}) {
  if (signal?.aborted) throw createAbortError();
  const resolvedName = String(fileName || file?.name || 'data.csv');
  const isXlsx = /\.xlsx$/i.test(resolvedName);

  let rawText = typeof text === 'string' ? text : null;
  let rawBuf = null;

  if (buffer instanceof ArrayBuffer) {
    rawBuf = buffer.slice(0);
  } else if (buffer instanceof Uint8Array) {
    rawBuf = buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
  } else if (file && typeof file.arrayBuffer === 'function') {
    if (isXlsx) {
      rawBuf = await file.arrayBuffer();
    } else {
      rawText = typeof file.text === 'function' ? await file.text() : new TextDecoder().decode(await file.arrayBuffer());
    }
  }

  if (signal?.aborted) throw createAbortError();

  if (isDocWorkerSupported()) {
    try {
      const payload = rawBuf
        ? { fileName: resolvedName, buffer: rawBuf }
        : { fileName: resolvedName, text: rawText || '' };
      const res = await callWorker('parse_spreadsheet', payload, { signal });
      return { parsed: res.parsed, usedWorker: true };
    } catch (err) {
      if (err?.name === 'AbortError') throw err;
      workerUnavailable = true;
    }
  }

  const input = rawBuf ? new Uint8Array(rawBuf) : (rawText ?? file ?? '');
  const parsed = await parseSpreadsheetInput(input, resolvedName);
  return { parsed, usedWorker: false };
}
