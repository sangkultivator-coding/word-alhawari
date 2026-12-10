/**
 * client.js - Klien API AI Multi-Provider (Gudang API)
 * Fitur:
 * 1. Otomatis Deteksi & Filter Model Stabil Google Gemini (Mengecualikan omni/preview berlimit 0).
 * 2. Rotasi Otomatis Antar-Model saat Kuota 429 / 404 (Per-Model Quota Resilience).
 * 3. Multi-Provider Gudang API: Gemini, Groq (Llama 3.3), DeepSeek (V3), Qwen, OpenAI-Compatible.
 * 4. Auto-Fallback Antar-Kunci di Gudang API saat seluruh model pada satu kunci habis kuota.
 */

import { store, getBuiltinFallbackConfigs, getBuiltinSystemKey } from '../state.js';
import { POLISHER_SYSTEM_PROMPT, buildPolisherUserPrompt, EDITOR_SYSTEM_PROMPT, buildEditorUserPrompt } from './prompts.js';
import {
  CHAT_COPILOT_SYSTEM_PROMPT,
  DIRECT_CANVAS_SYSTEM_SUFFIX,
  CONSULTATIVE_CHAT_SYSTEM_SUFFIX,
  SMART_CONSULT_SYSTEM_SUFFIX,
  isDirectExecutionCommand,
  isExplicitDraftNowCommand,
  classifyUserPromptIntent,
  buildChatCopilotUserPrompt,
  buildConversationHistoryForAi,
  normalizeAiChatResponse,
  validateMultiPageEditCompleteness
} from './chatEngine.js';
import { formatAttachmentsExtractionContext } from './documentOcr.js';
import {
  detectVaultFolderMentionInPrompt,
  loadVaultFolderAttachments,
  buildFolderSynthesisContext
} from './folderAnalyzer.js';
import { generateLongDocumentMultiStage } from './longDocumentEngine.js';
import { formatSmartNomorSurat } from '../letters/numbering.js';
import {
  heuristicAnalyzeColumns,
  normalizeAiMailMergeResult,
  extractAndMaskCanvasForAi,
  applyCanvasMappingPatch,
  heuristicMapCanvasWithExcel
} from '../letters/mailMerge.js';
import {
  getSchoolCodeFromProfile,
  detectTargetUnitFromText,
  resolveSchoolProfileForUnit,
  adaptTextForSchoolUnit
} from '../letters/schoolProfile.js';
import { applyStaffMatchesToAiResult } from '../letters/staffDirectory.js';
import { fetchSimdikStudentsCloud, fetchGeneralDocFileCloud, getStoredAuthToken } from '../sync/workspaceClient.js';
import { shouldAllowLayoutRestructure } from './surgicalEdit.js';
import {
  extractPageSetupFromAiPayload,
  normalizeAlignment,
  normalizeListStyle,
  ptToTwips
} from '../letters/wordFormat.js';

async function buildSimdikStudentPromptSupplement(userMessage = '') {
  if (typeof window === 'undefined' || !getStoredAuthToken()) return { text: '', detectedUnit: '' };
  const raw = String(userMessage || '').trim();
  if (!raw || raw.length < 4) return { text: '', detectedUnit: '' };

  const nisMatch = raw.match(/\b(\d{8,12})\b/);
  const hasStudentCue = /\b(siswa|siswi|murid|peserta\s+didik|anak|keterangan|aktif|panggilan|ortu|orang\s+tua|wali|pindah|mutasi|dispensasi|beasiswa|kelakuan\s+baik|skkb|nis|nisn|atas\s+nama|a\.n\.?)\b/i.test(raw);
  if (!nisMatch && !hasStudentCue) return { text: '', detectedUnit: '' };

  const stop = new Set([
    'buat', 'buatkan', 'bikinkan', 'tolong', 'surat', 'keterangan', 'siswa', 'siswi', 'murid',
    'aktif', 'untuk', 'atas', 'nama', 'panggilan', 'orang', 'tua', 'ortu', 'wali', 'pindah',
    'sekolah', 'mutasi', 'dispensasi', 'kelas', 'jurusan', 'smk', 'smp', 'al', 'hawari',
    'yang', 'bernama', 'dengan', 'nis', 'nisn', 'beasiswa', 'lomba', 'resmi', 'hari', 'ini'
  ]);

  let candidates = [];
  if (nisMatch) {
    candidates.push(nisMatch[1]);
  } else {
    const afterCue = raw.match(/(?:untuk|atas\s+nama|a\.n\.?|siswa|siswi|bernama)\s+([A-Za-zÀ-ÖØ-öø-ÿ'.\-]{3,}(?:\s+[A-Za-zÀ-ÖØ-öø-ÿ'.\-]{2,})?)/i);
    if (afterCue?.[1]) {
      const cleanedPhrase = afterCue[1]
        .split(/\s+/)
        .filter(w => !stop.has(w.toLowerCase()))
        .slice(0, 2)
        .join(' ')
        .trim();
      if (cleanedPhrase.length >= 3) candidates.push(cleanedPhrase);
    }
    if (candidates.length === 0) {
      const words = raw
        .replace(/[^A-Za-z0-9\s]/g, ' ')
        .split(/\s+/)
        .filter(w => w.length >= 4 && !stop.has(w.toLowerCase()));
      if (words.length > 0) candidates.push(words[0]);
    }
  }

  if (candidates.length === 0) return { text: '', detectedUnit: '' };

  try {
    const res = await fetchSimdikStudentsCloud({ q: candidates[0], activeOnly: 'false', limit: 6 });
    if (!res?.ok || !Array.isArray(res.students) || res.students.length === 0) {
      return { text: '', detectedUnit: '' };
    }
    const items = res.students.slice(0, 5);
    const lines = items.map((s, idx) =>
      `${idx + 1}. Nama: "${s.name}" | NIS: ${s.nis || '-'} | NISN: ${s.nisn || '-'} | Kelas/Jurusan: ${s.kelasJurusan || s.className || '-'} | Jenjang: ${s.schoolLevel || '-'} | TTL: ${s.ttl || '-'} | JK: ${s.gender || '-'} | Ortu: ${s.parentName || '-'} | Alamat: ${s.address || '-'} | TA: ${s.academicYear || '-'} | Status: ${s.isActive ? 'Aktif' : 'Non-Aktif/Alumni'}`
    );
    const detectedUnit = items.length === 1 ? (items[0].unitId || '') : '';
    return {
      detectedUnit,
      text: `\n\nDATA SISWA TERVERIFIKASI DARI DATABASE LIVE SIMDIK SEKOLAH (Gunakan biodata resmi ini secara persis tanpa mengarang angka NIS/kelas):\n${lines.join('\n')}`
    };
  } catch {
    return { text: '', detectedUnit: '' };
  }
}
const DEFAULT_PROXY_ENDPOINT = '/api/ai';

// Daftar prioritas model Google Gemini yang stabil (GA) pada Free Tier (Sesuai AI Studio Rate Limits)
// Prioritaskan model Flash-Lite yang berkecepatan tinggi (15 RPM) dibanding Flash standar (5 RPM)
export const STABLE_GEMINI_CANDIDATES = [
  'gemini-3.5-flash-lite',
  'gemini-flash-lite-latest',
  'gemini-3.1-flash-lite',
  'gemini-flash-latest',
  'gemini-3.5-flash',
  'gemini-3.8-flash'
];

export const LATEST_GEMINI_DEFAULT_MODEL = 'gemini-3.5-flash-lite';

// Cache in-memory dan localStorage untuk model yang terdeteksi
let cachedDetectedGeminiModel = null;
if (typeof localStorage !== 'undefined') {
  const saved = localStorage.getItem('detected_gemini_model');
  if (saved && !saved.includes('omni') && !saved.includes('2.0-flash') && !saved.includes('1.5-pro')) {
    cachedDetectedGeminiModel = saved;
  }
}

/**
 * Mendeteksi secara otomatis model Gemini stabil yang aktif dan tersedia untuk API Key yang diberikan.
 * Mengabaikan model omni/preview/experimental yang memiliki limit kuota 0 pada Free Tier.
 * @param {string} apiKey
 * @param {string} [baseUrl]
 * @returns {Promise<string>} Nama model terdeteksi (contoh: "gemini-2.5-flash")
 */
export async function detectActiveGeminiModel(apiKey, baseUrl = 'https://generativelanguage.googleapis.com/v1beta') {
  if (cachedDetectedGeminiModel) {
    return cachedDetectedGeminiModel;
  }

  if (!apiKey || !apiKey.trim()) {
    return LATEST_GEMINI_DEFAULT_MODEL;
  }

  try {
    const cleanKey = apiKey.trim();
    const endpoint = `${baseUrl.replace(/\/+$/, '')}/models?key=${cleanKey}`;
    const res = await fetch(endpoint, {
      method: 'GET',
      headers: { 'Content-Type': 'application/json' }
    });

    if (!res.ok) {
      console.warn(`[Gemini Auto-Detect] Gagal list models (${res.status}), menggunakan default ${LATEST_GEMINI_DEFAULT_MODEL}`);
      return LATEST_GEMINI_DEFAULT_MODEL;
    }

    const data = await res.json();
    const models = Array.isArray(data.models) ? data.models : [];

    // Filter model teks yang mendukung generateContent
    const textModels = models.filter(m => 
      Array.isArray(m.supportedGenerationMethods) && 
      m.supportedGenerationMethods.includes('generateContent')
    );

    if (textModels.length === 0) {
      return LATEST_GEMINI_DEFAULT_MODEL;
    }

    // Normalisasi nama-nama model yang tersedia
    const availableModelNames = textModels.map(m => (m.name || '').replace(/^models\//, '').toLowerCase());

    // 1. Cek prioritas model stabil teruji (menghindari omni/preview yang limit 0 pada free tier)
    for (const candidate of STABLE_GEMINI_CANDIDATES) {
      if (availableModelNames.includes(candidate.toLowerCase())) {
        cachedDetectedGeminiModel = candidate;
        if (typeof localStorage !== 'undefined') {
          localStorage.setItem('detected_gemini_model', candidate);
        }
        return candidate;
      }
    }

    // 2. Jika tidak ada yang cocok persis di kandidat utama, cari model flash yang aman non-omni, non-preview
    // Dahulukan varian 'lite' untuk latency sub-detik
    const safeFlashCandidates = textModels.filter(m => {
      const name = m.name.toLowerCase();
      return name.includes('flash') && 
        !name.includes('omni') && 
        !name.includes('preview') && 
        !name.includes('exp') && 
        !name.includes('vision') && 
        !name.includes('embedding');
    }).sort((a, b) => {
      const aLite = a.name.toLowerCase().includes('lite') ? 1 : 0;
      const bLite = b.name.toLowerCase().includes('lite') ? 1 : 0;
      return bLite - aLite;
    });

    if (safeFlashCandidates.length > 0) {
      const cleanName = safeFlashCandidates[0].name.replace(/^models\//, '').trim();
      cachedDetectedGeminiModel = cleanName;
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem('detected_gemini_model', cleanName);
      }
      return cleanName;
    }

    return LATEST_GEMINI_DEFAULT_MODEL;
  } catch (err) {
    console.warn('[Gemini Auto-Detect] Gagal mendeteksi otomatis model Gemini:', err);
    return LATEST_GEMINI_DEFAULT_MODEL;
  }
}

/**
 * Normalisasi model ID Google Gemini untuk mencegah penggunaan model usang atau model omni berlimit 0
 */
export function normalizeGeminiModel(modelName = '') {
  const m = modelName.trim().toLowerCase().replace(/^models\//, '');
  // Cegah model usang atau model omni-preview berlimit 0 (misal: gemini-omni-flash-preview, gemini-2.0-flash)
  if (!m || m.includes('omni') || m.includes('1.5-pro') || m.includes('2.0-flash') || m.includes('2-flash') || m === 'gemini-pro') {
    return cachedDetectedGeminiModel || LATEST_GEMINI_DEFAULT_MODEL;
  }
  return m;
}

/**
 * Ekstrak model rekomendasi dari pesan error Google jika ada
 */
export function extractSuggestedGeminiModel(errorMessage = '') {
  const targetedMatch = errorMessage.match(/(?:use|to)\s+models\/([a-zA-Z0-9\.\-_]+)/i);
  if (targetedMatch && targetedMatch[1]) {
    const candidate = targetedMatch[1];
    if (!candidate.includes('omni')) {
      return candidate;
    }
  }
  return null;
}

// Prioritas model Groq yang stabil dan aktif
export const STABLE_GROQ_CANDIDATES = [
  'openai/gpt-oss-120b',
  'qwen/qwen3.8-27b',
  'openai/gpt-oss-20b'
];

export const LATEST_GROQ_DEFAULT_MODEL = 'openai/gpt-oss-120b';

let cachedDetectedGroqModel = null;

/**
 * Mendeteksi secara otomatis model Groq aktif yang tersedia untuk API Key yang diberikan.
 * @param {string} apiKey
 * @param {string} [baseUrl]
 * @returns {Promise<string>}
 */
export async function detectActiveGroqModel(apiKey, baseUrl = 'https://api.groq.com/openai/v1') {
  if (cachedDetectedGroqModel) {
    return cachedDetectedGroqModel;
  }

  if (!apiKey || !apiKey.trim()) {
    return LATEST_GROQ_DEFAULT_MODEL;
  }

  try {
    const cleanKey = apiKey.trim();
    const endpoint = `${baseUrl.replace(/\/+$/, '')}/models`;
    const res = await fetch(endpoint, {
      method: 'GET',
      headers: {
        'Authorization': `Bearer ${cleanKey}`,
        'Content-Type': 'application/json'
      }
    });

    if (!res.ok) {
      return LATEST_GROQ_DEFAULT_MODEL;
    }

    const data = await res.json();
    const models = Array.isArray(data.data) ? data.data : [];

    // Filter model teks (bukan audio whisper atau prompt guard)
    const textModels = models.filter(m => {
      const id = (m.id || '').toLowerCase();
      return !id.includes('whisper') && 
        !id.includes('prompt-guard') && 
        !id.includes('safeguard') && 
        !id.includes('orpheus');
    });

    const modelIds = textModels.map(m => m.id);

    // Prioritaskan model unggulan
    for (const candidate of STABLE_GROQ_CANDIDATES) {
      if (modelIds.includes(candidate)) {
        cachedDetectedGroqModel = candidate;
        return candidate;
      }
    }

    if (modelIds.length > 0) {
      cachedDetectedGroqModel = modelIds[0];
      return modelIds[0];
    }

    return LATEST_GROQ_DEFAULT_MODEL;
  } catch (err) {
    console.warn('[Groq Auto-Detect] Gagal deteksi model Groq:', err);
    return LATEST_GROQ_DEFAULT_MODEL;
  }
}

/**
 * Normalisasi model Groq usang (llama-3.3-70b-versatile -> openai/gpt-oss-120b)
 */
export function normalizeGroqModel(modelName = '') {
  const m = modelName.trim().toLowerCase();
  if (!m || m.includes('llama-3.3') || m.includes('llama-3.1') || m.includes('mixtral')) {
    return cachedDetectedGroqModel || LATEST_GROQ_DEFAULT_MODEL;
  }
  return modelName;
}

export const STABLE_OPENAI_CANDIDATES = [
  'gpt-4o-mini',
  'gpt-4.1-mini',
  'gpt-5-nano',
  'gpt-5.4-mini',
  'gpt-4o'
];

export const LATEST_OPENAI_DEFAULT_MODEL = 'gpt-4o-mini';

let cachedDetectedOpenAiModel = null;

/**
 * Mendeteksi model ChatGPT / OpenAI aktif yang tersedia untuk API Key yang diberikan.
 */
export async function detectActiveOpenAiModel(apiKey, baseUrl = 'https://api.openai.com/v1') {
  if (cachedDetectedOpenAiModel) return cachedDetectedOpenAiModel;
  const cleanKey = String(apiKey || '').trim();
  if (!cleanKey) return LATEST_OPENAI_DEFAULT_MODEL;

  try {
    const endpoint = `${baseUrl.replace(/\/+$/, '')}/models`;
    const res = await fetch(endpoint, {
      headers: { Authorization: `Bearer ${cleanKey}` }
    });
    if (!res.ok) return LATEST_OPENAI_DEFAULT_MODEL;
    const data = await res.json();
    const modelIds = (Array.isArray(data?.data) ? data.data : []).map(m => String(m?.id || ''));
    for (const candidate of STABLE_OPENAI_CANDIDATES) {
      if (modelIds.includes(candidate)) {
        cachedDetectedOpenAiModel = candidate;
        return candidate;
      }
    }
    const gptHit = modelIds.find(id => /^gpt-(4o|4\.1|5)/i.test(id) && !/audio|realtime|tts|transcribe|image|search|codex/i.test(id));
    if (gptHit) {
      cachedDetectedOpenAiModel = gptHit;
      return gptHit;
    }
    return LATEST_OPENAI_DEFAULT_MODEL;
  } catch {
    return LATEST_OPENAI_DEFAULT_MODEL;
  }
}

/**
 * Membersihkan format output markdown ```json ... ```
 */
export function cleanJsonOutput(raw) {
  if (!raw) return '';
  let str = String(raw).trim();
  const fenceMatch = str.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
  if (fenceMatch) {
    str = fenceMatch[1].trim();
  } else if (str.startsWith('```json')) {
    str = str.replace(/^```json\s*/i, '').replace(/```\s*$/, '').trim();
  } else if (str.startsWith('```')) {
    str = str.replace(/^```\s*/, '').replace(/```\s*$/, '').trim();
  }
  if (!str.startsWith('{') && !str.startsWith('[')) {
    const firstBrace = str.indexOf('{');
    const lastBrace = str.lastIndexOf('}');
    if (firstBrace !== -1 && lastBrace > firstBrace) {
      return str.slice(firstBrace, lastBrace + 1).trim();
    }
  }
  return str.trim();
}

/**
 * Mendapatkan konfigurasi AI aktif dari State Store
 */
export function getActiveAiConfig() {
  const active = store.getActiveApi();
  if (active) return active;

  return {
    id: 'gemini-default',
    label: 'Google Gemini (Otomatis)',
    provider: 'gemini',
    model: LATEST_GEMINI_DEFAULT_MODEL,
    apiKey: '',
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta',
    isActive: true
  };
}

/**
 * Menyimpan konfigurasi kompatibilitas ke localStorage
 */
export function saveAiConfig({ apiKey, model, useProxy }) {
  if (typeof localStorage === 'undefined') return;
  if (apiKey !== undefined) localStorage.setItem('ai_api_key', apiKey.trim());
  if (model !== undefined) localStorage.setItem('ai_model', model.trim());
  if (useProxy !== undefined) localStorage.setItem('ai_use_proxy', String(useProxy));
}

/**
 * Melakukan panggilan API AI ke provider tunggal dengan Rotasi Model Otomatis saat 429/404/Timeout
 */
export async function executeAiRequest({
  config,
  prompt,
  systemPrompt,
  stream = false,
  onChunk,
  signal,
  timeoutMs,
  maxOutputTokens = 8192,
  attachments = null,
  conversationHistory = []
}) {
  const hasAttachments = Array.isArray(attachments) && attachments.length > 0;
  const effectiveTimeoutMs = timeoutMs || (hasAttachments ? 45000 : 28000);
  const resolvedMaxTokens = Math.max(2048, Number(maxOutputTokens) || 8192);
  const provider = config.provider || 'gemini';
  const apiKey = (config.apiKey || '').trim();
  const safeHistory = Array.isArray(conversationHistory)
    ? conversationHistory.filter(h => h && (h.role === 'user' || h.role === 'assistant') && String(h.text || '').trim())
    : [];

  // 1. PROVIDER: GOOGLE GEMINI
  if (provider === 'gemini') {
    const baseUrl = config.baseUrl || 'https://generativelanguage.googleapis.com/v1beta';

    if (!apiKey) {
      // Coba proxy Cloudflare
      const res = await fetch(DEFAULT_PROXY_ENDPOINT, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ prompt, systemPrompt, stream, model: normalizeGeminiModel(config.model), attachments, conversationHistory: safeHistory }),
        signal
      });
      if (!res.ok) {
        const errJson = await res.json().catch(() => ({}));
        throw new Error(errJson.error || `Proxy Gemini Gagal (${res.status})`);
      }
      const data = await res.json();
      return data.text || '';
    }

    // Tentukan model awal yang aman (menghindari omni)
    let initialModel = normalizeGeminiModel(config.model);
    if (!initialModel || initialModel.includes('omni') || initialModel.includes('2.0-flash')) {
      initialModel = await detectActiveGeminiModel(apiKey, baseUrl);
    }

    // Siapkan daftar model yang akan dicoba secara berurutan jika terjadi 429, 404, atau Timeout
    const modelsToTry = [
      initialModel,
      ...STABLE_GEMINI_CANDIDATES.filter(m => m !== initialModel)
    ];

    const buildGeminiPayload = (targetModel) => {
      const generationConfig = {
        temperature: 0.2,
        maxOutputTokens: resolvedMaxTokens,
        responseMimeType: 'application/json'
      };
      // thinkingBudget hanya didukung seri Gemini 2.5; seri 3.5+ / -latest menolak argumen ini (400 INVALID_ARGUMENT)
      if (String(targetModel).startsWith('gemini-2.5')) {
        generationConfig.thinkingConfig = { thinkingBudget: 0 };
      }
      const historyContents = safeHistory.map((h) => ({
        role: h.role === 'assistant' ? 'model' : 'user',
        parts: [{ text: String(h.text || '') }]
      }));
      const userParts = [{ text: prompt }];
      if (hasAttachments) {
        attachments.forEach((att) => {
          if (Array.isArray(att?.ocrImages) && att.ocrImages.length > 0) {
            att.ocrImages.forEach((imgPart) => {
              if (imgPart?.base64Data && imgPart?.mimeType) {
                userParts.push({
                  inlineData: {
                    mimeType: imgPart.mimeType,
                    data: imgPart.base64Data
                  }
                });
              }
            });
          } else if (att?.base64Data && att?.mimeType) {
            const isPdfWithEnoughText = String(att.mimeType).includes('pdf')
              && !att.needsOcr
              && String(att.extractedText || '').trim().length >= 80;
            if (!isPdfWithEnoughText) {
              userParts.push({
                inlineData: {
                  mimeType: att.mimeType,
                  data: att.base64Data
                }
              });
            }
          }
        });
      }
      const nextPayload = {
        contents: [...historyContents, { role: 'user', parts: userParts }],
        generationConfig
      };
      if (systemPrompt) {
        nextPayload.systemInstruction = { parts: [{ text: systemPrompt }] };
      }
      return nextPayload;
    };

    let lastGeminiError = null;

    for (const targetModel of modelsToTry) {
      let timeoutId = null;
      const attemptController = new AbortController();
      timeoutId = setTimeout(() => {
        attemptController.abort(new Error(`Timeout: Model ${targetModel} tidak merespons dalam ${effectiveTimeoutMs / 1000} detik.`));
      }, effectiveTimeoutMs);

      const abortHandler = () => attemptController.abort();
      if (signal) {
        if (signal.aborted) throw new Error('Pembuatan surat dibatalkan oleh pengguna.');
        signal.addEventListener('abort', abortHandler, { once: true });
      }

      try {
        const payload = buildGeminiPayload(targetModel);
        const endpoint = `${baseUrl}/models/${targetModel}:${stream ? 'streamGenerateContent?alt=sse&' : 'generateContent?'}key=${apiKey}`;
        let res = await fetch(endpoint, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload),
          signal: attemptController.signal
        });

        // Jika Google API mengembalikan 400 karena parameter thinkingConfig tidak didukung pada model tertentu:
        if (!res.ok && res.status === 400) {
          const errPeek = await res.clone().text().catch(() => '');
          if (errPeek.includes('thinkingConfig') || errPeek.includes('thinkingBudget') || errPeek.includes('unknown') || errPeek.includes('INVALID_ARGUMENT')) {
            const fallbackPayload = {
              contents: payload.contents,
              generationConfig: {
                temperature: 0.2,
                responseMimeType: 'application/json'
              }
            };
            if (payload.systemInstruction) fallbackPayload.systemInstruction = payload.systemInstruction;
            res = await fetch(endpoint, {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify(fallbackPayload),
              signal: attemptController.signal
            });
          }
        }

        if (res.ok) {
          // Model ini berhasil! Simpan ke cache & perbarui entri di Gudang API jika berbeda
          cachedDetectedGeminiModel = targetModel;
          if (typeof localStorage !== 'undefined') {
            localStorage.setItem('detected_gemini_model', targetModel);
          }
          if (config.id && config.model !== targetModel) {
            store.updateApiVaultEntry(config.id, {
              model: targetModel,
              label: `Google Gemini (${targetModel})`
            });
          }

          if (stream && res.body && onChunk) {
            return readGeminiStream(res.body, onChunk);
          }

          const data = await res.json();
          return data.candidates?.[0]?.content?.parts?.[0]?.text || '';
        }

        const errText = await res.text();

        // 429 Quota Exceeded atau 404 Not Found:
        // Coba model stabil lainnya di key yang sama!
        if (res.status === 429 || res.status === 404) {
          console.warn(`[Gemini Rotasi] Model ${targetModel} mengalami status ${res.status}. Mencoba model alternatif...`);
          lastGeminiError = new Error(
            res.status === 429
              ? `Kuota Free Tier untuk model ${targetModel} telah mencapai batas harian (429: Resource Exhausted).`
              : `Model ${targetModel} tidak tersedia untuk API key ini (404).`
          );
          continue; // Lanjut ke candidate berikutnya
        }

        throw new Error(`Panggilan Gemini API Gagal (${res.status}): ${errText}`);
      } catch (reqErr) {
        if (signal && signal.aborted) {
          throw new Error('Pembuatan surat dibatalkan oleh pengguna.');
        }
        console.warn(`[Gemini Rotasi] Model ${targetModel} mengalami kendala/timeout (${reqErr.message}). Mencoba model alternatif...`);
        lastGeminiError = reqErr;
      } finally {
        if (timeoutId) clearTimeout(timeoutId);
        if (signal) signal.removeEventListener('abort', abortHandler);
      }
    }

    // Jika seluruh model stabil pada kunci ini telah habis kuota atau timeout:
    throw lastGeminiError || new Error('Seluruh model Google Gemini pada API key ini telah mencapai batas kuota atau tidak merespons.');
  }

  // 2. PROVIDER: OPENAI-COMPATIBLE (GROQ, DEEPSEEK, QWEN, OPENROUTER, OPENAI, OLLAMA)
  let endpoint = config.baseUrl || 'https://api.groq.com/openai/v1';
  if (!endpoint.endsWith('/chat/completions')) {
    endpoint = endpoint.replace(/\/+$/, '') + '/chat/completions';
  }

  let modelId = config.model;
  if (provider === 'groq') {
    modelId = normalizeGroqModel(modelId);
  } else if (provider === 'deepseek') {
    modelId = modelId || 'deepseek-chat';
  } else {
    modelId = modelId || 'gpt-4o-mini';
  }

  const messages = [];
  if (systemPrompt) {
    messages.push({ role: 'system', content: systemPrompt });
  }
  for (const h of safeHistory) {
    messages.push({ role: h.role === 'assistant' ? 'assistant' : 'user', content: String(h.text || '') });
  }
  if (hasAttachments) {
    const visualImageParts = [];
    for (const a of attachments) {
      if (Array.isArray(a?.ocrImages) && a.ocrImages.length > 0) {
        for (const imgPart of a.ocrImages) {
          if (imgPart?.base64Data && String(imgPart?.mimeType || '').startsWith('image/')) {
            visualImageParts.push({ mimeType: imgPart.mimeType, base64Data: imgPart.base64Data });
          }
        }
      } else if (String(a?.mimeType || '').startsWith('image/') && a?.base64Data) {
        visualImageParts.push({ mimeType: a.mimeType, base64Data: a.base64Data });
      }
    }
    const needsVisualPixels = attachments.some((a) => {
      const hasExtracted = Boolean(String(a?.extractedText || a?.ocrText || '').trim());
      return a?.needsOcr || (!hasExtracted && Boolean(a?.base64Data));
    });
    const supportsVision = provider === 'openai';

    if (!needsVisualPixels) {
      // Semua isi dokumen (PDF teks/Word/Excel/PPTX/hasil OCR) sudah tersedia dalam teks prompt
      messages.push({ role: 'user', content: prompt });
    } else if (supportsVision && visualImageParts.length > 0) {
      messages.push({
        role: 'user',
        content: [
          { type: 'text', text: prompt },
          ...visualImageParts.map((imgPart) => ({
            type: 'image_url',
            image_url: { url: `data:${imgPart.mimeType};base64,${imgPart.base64Data}` }
          }))
        ]
      });
    } else {
      throw new Error(`Provider ${provider.toUpperCase()} tidak mendukung OCR visual langsung; memutar ke Gemini Vision.`);
    }
  } else {
    messages.push({ role: 'user', content: prompt });
  }

  const headers = {
    'Content-Type': 'application/json'
  };
  if (apiKey) {
    headers['Authorization'] = `Bearer ${apiKey}`;
  }

  const isReasoningOpenAi = provider === 'openai' && /^(?:o\d|gpt-5)/i.test(modelId);
  const bodyPayload = {
    model: modelId,
    messages,
    ...(!isReasoningOpenAi ? { temperature: 0.2, max_tokens: resolvedMaxTokens } : { max_completion_tokens: resolvedMaxTokens }),
    response_format: { type: 'json_object' },
    stream: false
  };

  const attemptController = new AbortController();
  const timeoutId = setTimeout(() => {
    attemptController.abort(new Error(`Timeout (${effectiveTimeoutMs / 1000}s) saat memanggil ${provider.toUpperCase()}`));
  }, effectiveTimeoutMs);

  const abortHandler = () => attemptController.abort();
  if (signal) {
    if (signal.aborted) throw new Error('Pembuatan surat dibatalkan oleh pengguna.');
    signal.addEventListener('abort', abortHandler, { once: true });
  }

  let res;
  try {
    res = await fetch(endpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(bodyPayload),
      signal: attemptController.signal
    });

    // Self-Healing jika model Groq atau OpenAI 404 (model terdeprekasi / tidak tersedia)
    if (!res.ok && res.status === 404 && (provider === 'groq' || (provider === 'openai' && endpoint.includes('openai.com')))) {
      const errText = await res.text();
      if (errText.includes('model_not_found') || errText.includes('does not exist')) {
        const detected = provider === 'groq'
          ? await detectActiveGroqModel(apiKey, config.baseUrl)
          : await detectActiveOpenAiModel(apiKey, config.baseUrl);
        if (detected && detected !== modelId) {
          console.warn(`[${provider.toUpperCase()} Self-Healing] Beralih otomatis ke model aktif: ${detected}`);
          if (provider === 'groq') cachedDetectedGroqModel = detected;
          else cachedDetectedOpenAiModel = detected;
          bodyPayload.model = detected;
          if (/^(?:o\d|gpt-5)/i.test(detected)) delete bodyPayload.temperature;

          if (config.id) {
            store.updateApiVaultEntry(config.id, {
              model: detected,
              label: provider === 'groq'
                ? `Groq (${detected.split('/')[1] || detected})`
                : `ChatGPT - OpenAI (${detected})`
            });
          }

          res = await fetch(endpoint, {
            method: 'POST',
            headers,
            body: JSON.stringify(bodyPayload),
            signal: attemptController.signal
          });
        }
      }
    }
  } catch (reqErr) {
    if (signal && signal.aborted) {
      throw new Error('Pembuatan surat dibatalkan oleh pengguna.');
    }
    throw reqErr;
  } finally {
    clearTimeout(timeoutId);
    if (signal) signal.removeEventListener('abort', abortHandler);
  }

  if (!res.ok) {
    const errText = await res.text();
    let friendlyMessage = errText;
    try {
      const errObj = JSON.parse(errText);
      const errMsg = String(errObj.error?.message || '');
      const errCode = String(errObj.error?.code || '');
      const errType = String(errObj.error?.type || '');
      if (
        res.status === 402
        || errType === 'insufficient_balance_error'
        || errType === 'insufficient_quota'
        || errCode === 'insufficient_quota'
        || /Insufficient Balance|no credits remaining|exceeded your current quota/i.test(errMsg)
      ) {
        const platformHost = provider === 'openai' ? 'platform.openai.com/settings/organization/billing' : `${provider}.com`;
        friendlyMessage = `Saldo/Kredit Akun ${provider.toUpperCase()} Habis ($0.00). Isi kredit di ${platformHost} atau gunakan alternatif GRATIS (Google Gemini / Groq) di Gudang API.`;
      } else if (res.status === 401) {
        friendlyMessage = `Kunci API ${provider.toUpperCase()} tidak valid atau salah ketik. Periksa kembali API Key Anda.`;
      } else if (res.status === 429) {
        friendlyMessage = `Batas Kuota / Rate Limit ${provider.toUpperCase()} tercapai (429). Coba kembali beberapa saat lagi atau gunakan kunci lain di Gudang API.`;
      } else if (errMsg) {
        friendlyMessage = errMsg;
      }
    } catch (e) {}

    throw new Error(`Panggilan ${provider.toUpperCase()} Gagal (${res.status}): ${friendlyMessage}`);
  }

  const data = await res.json();
  return data.choices?.[0]?.message?.content || '';
}

/**
 * Panggilan AI Terpusat dengan Gudang API & Otomatis Fallback Antar-Kunci
 */
export async function callAiApi({
  prompt,
  systemPrompt,
  stream = false,
  onChunk,
  signal,
  timeoutMs,
  maxOutputTokens = 8192,
  preferredApiId,
  attachments = null,
  preferGeminiForMultimodal = false,
  conversationHistory = []
}) {
  const vault = store.getApiVault();
  const candidateConfigs = [];
  const seenKeys = new Set();

  const resolveConfig = (item) => {
    if (!item) return null;
    const rawKey = (item.apiKey || '').trim();
    const resolvedKey = rawKey || getBuiltinSystemKey(item.id) || '';
    return resolvedKey === rawKey ? item : { ...item, apiKey: resolvedKey };
  };

  const pushIfUsable = (item) => {
    const resolved = resolveConfig(item);
    if (!resolved) return;
    const isOllama = (resolved.provider || '').toLowerCase() === 'ollama';
    if (!resolved.apiKey && !isOllama) return;
    const dedupeKey = `${resolved.id || ''}|${resolved.provider || ''}|${resolved.apiKey || ''}`;
    if (seenKeys.has(dedupeKey)) return;
    seenKeys.add(dedupeKey);
    candidateConfigs.push(resolved);
  };

  if (preferredApiId) {
    pushIfUsable(vault.find(v => v.id === preferredApiId));
  }

  if (preferGeminiForMultimodal) {
    vault.filter(v => (v.provider || '').toLowerCase() === 'gemini').forEach(pushIfUsable);
    getBuiltinFallbackConfigs().filter(v => (v.provider || '').toLowerCase() === 'gemini').forEach(pushIfUsable);
  }

  pushIfUsable(store.getActiveApi());

  // Tambahkan cadangan lain di gudang yang memiliki apiKey
  for (const item of vault) {
    pushIfUsable(item);
  }

  // Fallback otomatis ke API bawaan sistem jika pengguna belum mengatur atau menghapus kunci
  for (const builtinCfg of getBuiltinFallbackConfigs()) {
    pushIfUsable(builtinCfg);
  }

  if (candidateConfigs.length === 0) {
    candidateConfigs.push({
      id: 'fallback-gemini',
      provider: 'gemini',
      model: LATEST_GEMINI_DEFAULT_MODEL,
      apiKey: '',
      baseUrl: 'https://generativelanguage.googleapis.com/v1beta'
    });
  }

  let lastError = null;

  for (let i = 0; i < candidateConfigs.length; i++) {
    if (signal && signal.aborted) {
      throw new Error('Pembuatan surat dibatalkan oleh pengguna.');
    }
    const config = candidateConfigs[i];
    try {
      const result = await executeAiRequest({
        config,
        prompt,
        systemPrompt,
        stream,
        onChunk,
        signal,
        timeoutMs,
        maxOutputTokens,
        attachments,
        conversationHistory
      });
      return result;
    } catch (err) {
      if (signal && signal.aborted) {
        throw new Error('Pembuatan surat dibatalkan oleh pengguna.');
      }
      lastError = err;
      console.warn(`[Gudang API] Gagal menggunakan ${config.label || config.model} (${err.message}). Mencoba cadangan berikutnya...`);
    }
  }

  throw lastError || new Error('Tidak ada API AI yang dapat dihubungi. Periksa kunci di Gudang API.');
}

/**
 * Panggilan AI Terstruktur dengan Validasi Skema & Retry Maksimal 2x
 */
export async function callAiWithValidation({
  prompt,
  systemPrompt,
  validator,
  onChunk,
  signal,
  timeoutMs,
  maxOutputTokens = 8192,
  preferredApiId,
  attachments = null,
  preferGeminiForMultimodal = false,
  conversationHistory = []
}) {
  let attempts = 0;
  const maxRetries = 2;
  let currentPrompt = prompt;
  let lastErrors = [];

  while (attempts <= maxRetries) {
    if (signal && signal.aborted) {
      throw new Error('Pembuatan surat dibatalkan oleh pengguna.');
    }
    try {
      const rawText = await callAiApi({
        prompt: currentPrompt,
        systemPrompt,
        stream: !!onChunk,
        onChunk,
        signal,
        timeoutMs,
        maxOutputTokens,
        preferredApiId,
        attachments,
        preferGeminiForMultimodal,
        conversationHistory
      });

      const cleaned = cleanJsonOutput(rawText);
      let parsed;
      try {
        parsed = JSON.parse(cleaned);
      } catch (jsonErr) {
        throw new Error(`Output bukan format JSON yang valid: ${jsonErr.message}`);
      }

      // Validasi terhadap validator yang diberikan
      const validationResult = validator(parsed);
      if (validationResult.valid) {
        return parsed;
      }

      lastErrors = validationResult.errors || ['Format tidak sesuai spesifikasi skema.'];
    } catch (err) {
      lastErrors = [err.message];
    }

    attempts++;
    if (attempts <= maxRetries) {
      currentPrompt = `
Permintaan sebelumnya menghasilkan data yang tidak valid:
${lastErrors.join('\n')}

Silakan perbaiki kesalahan di atas dan hasilkan JSON murni yang valid sesuai spesifikasi.
Kueri awal:
${prompt}
      `.trim();
    }
  }

  throw new Error(`AI gagal menghasilkan data yang valid setelah ${maxRetries} kali percobaan retry:\n- ${lastErrors.join('\n- ')}`);
}

/**
 * Panggilan AI Copilot Percakapan Multi-Turn (gaya ChatGPT + Eksekusi Surgical/Draft Surat)
 */
export async function callAiChatTurn({
  conversationHistory = [],
  userMessage = '',
  activeDocumentSnapshot = null,
  targetWorkspace = 'smart-canvas',
  schoolProfile = null,
  preferredUnitId = 'auto',
  preferredApiId = null,
  attachments = null,
  attachmentsMeta = [],
  folderManifest = null,
  allowLayoutRestructure,
  executionMode = 'confirm',
  activeModeTab = '',
  onProgress = null,
  signal
} = {}) {
  const stateNow = store.getState();
  const baseSchool = schoolProfile || store.getSchoolProfile();
  const explicitUnit = (preferredUnitId === 'smp' || preferredUnitId === 'smk') ? preferredUnitId : null;
  const openDocText = activeDocumentSnapshot
    ? [
        activeDocumentSnapshot.letterTitle || '',
        activeDocumentSnapshot.nomorSurat || '',
        activeDocumentSnapshot.signer?.name || '',
        ...(activeDocumentSnapshot.pages?.[0]?.blocks || [])
          .slice(0, 6)
          .map((b) => (b.text || (Array.isArray(b.lines) ? b.lines.join(' ') : '')))
      ].join(' ')
    : '';
  const detectedFromPrompt = detectTargetUnitFromText(userMessage, null);
  const detectedFromOpenDoc = targetWorkspace !== 'none' && openDocText
    ? detectTargetUnitFromText(openDocText, null)
    : null;
  const recentHistoryText = (conversationHistory || []).slice(-3).map(m => m?.text || '').join(' ');
  const detectedFromHistory = detectTargetUnitFromText(recentHistoryText, null);
  const simdikSupplement = await buildSimdikStudentPromptSupplement(userMessage);
  const resolvedUnitId = explicitUnit
    || detectedFromPrompt
    || simdikSupplement.detectedUnit
    || detectedFromOpenDoc
    || detectedFromHistory
    || baseSchool?.unitId
    || 'smk';
  const school = resolveSchoolProfileForUnit(resolvedUnitId, baseSchool, stateNow.kopGallery || []);

  const dateStr = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const kbSelection = store.getSmartAiReferencesForPrompt(String(userMessage || '').slice(0, 600), 3);
  const staffDirectory = store.getStaffDirectory();
  const allowRestructure = allowLayoutRestructure !== undefined
    ? Boolean(allowLayoutRestructure)
    : shouldAllowLayoutRestructure(userMessage);

  let effectiveAttachments = Array.isArray(attachments) ? attachments.filter(Boolean) : [];
  let effectiveManifest = folderManifest || null;
  let effectiveAttMeta = Array.isArray(attachmentsMeta) ? [...attachmentsMeta] : [];

  if (effectiveAttachments.length === 0) {
    const vaultFolderMatch = detectVaultFolderMentionInPrompt(
      userMessage,
      typeof store.getGeneralDocuments === 'function' ? store.getGeneralDocuments() : []
    );
    if (vaultFolderMatch) {
      const vaultLoaded = await loadVaultFolderAttachments(vaultFolderMatch, {
        storeRef: store,
        fetchCloudFileFn: fetchGeneralDocFileCloud,
        onProgress
      });
      if (vaultLoaded.attachments.length > 0) {
        effectiveAttachments = vaultLoaded.attachments;
        effectiveManifest = vaultLoaded.folderManifest;
        effectiveAttMeta = vaultLoaded.attachments.map(({ id, name, mimeType, sizeKb, kind, pageCount, extractionMethod, summaryLabel, needsOcr }) => ({
          id, name, mimeType, sizeKb, kind, pageCount, extractionMethod, summaryLabel, needsOcr
        }));
      }
    }
  }

  const hasAttachments = effectiveAttachments.length > 0;
  const intentHint = classifyUserPromptIntent(userMessage, {
    hasActiveDoc: Boolean(activeDocumentSnapshot && targetWorkspace !== 'none'),
    activeModeTab,
    hasAttachments,
    attachmentCount: effectiveAttachments.length,
    hasFolder: Boolean(effectiveManifest)
  });

  if (intentHint.useMultiStageLongDoc && (executionMode !== 'consult' || isExplicitDraftNowCommand(userMessage))) {
    const effectiveTargetPages = intentHint.requestedPageCount > 0
      ? intentHint.requestedPageCount
      : Math.min(24, Math.max(8, effectiveAttachments.length * 2 + 6));
    const longRes = await generateLongDocumentMultiStage({
      userMessage,
      targetPages: effectiveTargetPages,
      documentProfile: intentHint.documentProfile,
      attachments: effectiveAttachments,
      folderManifest: effectiveManifest,
      schoolProfile: school,
      preferredApiId,
      conversationHistory,
      signal,
      onProgress,
      aiCaller: (opts) => callAiApi(opts)
    });
    return {
      ...longRes,
      targetUnitId: school.unitId,
      schoolProfile: school,
      kbSelection
    };
  }

  const extractedAttachmentsContext = (hasAttachments || effectiveManifest)
    ? ((effectiveManifest || effectiveAttachments.length > 2)
        ? buildFolderSynthesisContext(effectiveAttachments, effectiveManifest, { maxTotalChars: 58000 })
        : formatAttachmentsExtractionContext(effectiveAttachments))
    : '';

  const userPrompt = buildChatCopilotUserPrompt({
    userMessage,
    activeDocumentSnapshot,
    targetWorkspace,
    schoolName: school.schoolName,
    principalName: school.principalName,
    schoolCode: getSchoolCodeFromProfile(school),
    unitId: school.unitId,
    npsn: school.npsn,
    address: school.address,
    tuName: school.tuName,
    dateStr,
    staffDirectory,
    references: kbSelection.references,
    matchMode: kbSelection.matchMode,
    totalKnowledgeCount: kbSelection.totalKnowledgeCount,
    allowLayoutRestructure: allowRestructure,
    attachmentsMeta: effectiveAttMeta,
    extractedAttachmentsContext,
    activeModeTab,
    hasFolder: Boolean(effectiveManifest),
    executionMode
  }) + (simdikSupplement.text || '');

  const historySlice = buildConversationHistoryForAi(conversationHistory, 8);

  let effectiveSystemPrompt = CHAT_COPILOT_SYSTEM_PROMPT;
  if (executionMode === 'direct_apply') {
    effectiveSystemPrompt = `${CHAT_COPILOT_SYSTEM_PROMPT}\n\n${DIRECT_CANVAS_SYSTEM_SUFFIX}`;
  } else if (executionMode === 'consult') {
    effectiveSystemPrompt = `${CHAT_COPILOT_SYSTEM_PROMPT}\n\n${CONSULTATIVE_CHAT_SYSTEM_SUFFIX}`;
  } else if (executionMode === 'smart_consult') {
    effectiveSystemPrompt = `${CHAT_COPILOT_SYSTEM_PROMPT}\n\n${SMART_CONSULT_SYSTEM_SUFFIX}`;
  }

  const expectsDirectAction = executionMode === 'direct_apply'
    && !intentHint.isAnalyze
    && isDirectExecutionCommand(userMessage);
  const needsGeminiMultimodal = hasAttachments && effectiveAttachments.some((a) =>
    a?.needsOcr || (Array.isArray(a?.ocrImages) && a.ocrImages.length > 0) || (a?.base64Data && !String(a?.extractedText || '').trim())
  );
  const turnTimeoutMs = intentHint.isLongDocument ? 65000 : (hasAttachments ? 50000 : 30000);
  const turnMaxTokens = intentHint.isLongDocument ? 16384 : 8192;

  const parsed = await callAiWithValidation({
    prompt: userPrompt,
    systemPrompt: effectiveSystemPrompt,
    preferredApiId,
    attachments: hasAttachments ? effectiveAttachments : null,
    preferGeminiForMultimodal: needsGeminiMultimodal,
    timeoutMs: turnTimeoutMs,
    maxOutputTokens: turnMaxTokens,
    conversationHistory: historySlice,
    signal,
    validator: (data) => {
      if (!data || typeof data !== 'object') {
        return { valid: false, errors: ['Output harus berupa objek JSON percakapan AI.'] };
      }
      if (expectsDirectAction) {
        const hasDraft = Boolean(
          data.letterDraft && typeof data.letterDraft === 'object'
          && (Array.isArray(data.letterDraft.blocks) || data.letterDraft.templatePreset || data.letterDraft.letterTitle)
        ) || (Array.isArray(data.blocks) && data.blocks.length > 0) || Boolean(data.templatePreset);
        const hasEdit = Boolean(
          data.editPlan && typeof data.editPlan === 'object'
          && ((Array.isArray(data.editPlan.patches) && data.editPlan.patches.length > 0)
            || (Array.isArray(data.editPlan.blocks) && data.editPlan.blocks.length > 0))
        ) || (Array.isArray(data.patches) && data.patches.length > 0);
        if (!hasDraft && !hasEdit) {
          return {
            valid: false,
            errors: ['Mode Kanvas Langsung AKTIF: perintah menyuruh membuat/mengubah surat. WAJIB kembalikan intent "create_letter" beserta letterDraft lengkap atau "edit_letter" beserta editPlan lengkap, bukan hanya intent "chat".']
          };
        }
      }
      const multiPageCheck = validateMultiPageEditCompleteness(data, {
        userMessage,
        activeDocumentSnapshot,
        hasAttachments
      });
      if (!multiPageCheck.valid) {
        return multiPageCheck;
      }
      return { valid: true, errors: [] };
    }
  });

  const normalized = normalizeAiChatResponse(parsed, {
    userMessage,
    hasActiveDoc: Boolean(activeDocumentSnapshot && targetWorkspace !== 'none'),
    allowLayoutRestructure: allowRestructure,
    executionMode,
    targetUnitId: school.unitId,
    targetSchoolProfile: school,
    staffDirectory
  });

  return {
    ...normalized,
    targetUnitId: school.unitId,
    schoolProfile: school,
    kbSelection
  };
}

/**
 * Pembaca SSE stream untuk Gemini
 */
async function readGeminiStream(streamBody, onChunk) {
  const reader = streamBody.getReader();
  const decoder = new TextDecoder('utf-8');
  let accumulatedText = '';

  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;

      const chunk = decoder.decode(value, { stream: true });
      const lines = chunk.split('\n');
      for (const line of lines) {
        if (line.startsWith('data: ')) {
          try {
            const dataObj = JSON.parse(line.slice(6));
            const partText = dataObj.candidates?.[0]?.content?.parts?.[0]?.text || '';
            accumulatedText += partText;
            if (onChunk) onChunk(accumulatedText, partText);
          } catch (e) {}
        }
      }
    }
  } finally {
    reader.releaseLock();
  }

  return accumulatedText;
}

/**
 * Merapihkan draf atau teks dokumen/surat yang berantakan menggunakan AI (AI Document Polisher)
 * Menata ulang tata bahasa, ejaan PUEBI, nomor surat, identitas/jadwal, dan struktur surat dinas resmi.
 * @param {string} messyText 
 * @param {object} [options]
 * @returns {Promise<object>} Document Model JSON resmi
 */
/**
 * Mengonversi array blok output JSON AI menjadi DocumentModel blocks standar aplikasi.
 * Dipakai bersama oleh AI Polisher dan Kanvas Word Pro agar dukungan tabel, pageBreak,
 * list, heading, paragraf, dan identityTable selalu konsisten.
 */
export function convertAiBlocksToDocumentBlocks(parsedBlocks = []) {
  const result = [];
  if (!Array.isArray(parsedBlocks)) return result;

  for (const b of parsedBlocks) {
    if (!b || !b.type) continue;
    if (b.type === 'pageBreak') {
      result.push({ type: 'pageBreak' });
    } else if (b.type === 'divider') {
      result.push({ type: 'divider', ...(b.double ? { double: true } : {}), ...(b.color ? { color: b.color } : {}) });
    } else if ((b.type === 'callout' || b.type === 'blockquote') && (b.text || Array.isArray(b.runs))) {
      result.push({
        type: 'callout',
        alignment: normalizeAlignment(b.alignment) || 'left',
        ...(b.accentColor ? { accentColor: b.accentColor } : {}),
        ...(b.bgColor ? { bgColor: b.bgColor } : {}),
        runs: Array.isArray(b.runs) && b.runs.length > 0
          ? b.runs
          : [{ text: String(b.text || '').trim() }]
      });
    } else if (b.type === 'image' && b.src) {
      result.push({
        type: 'image',
        src: String(b.src),
        widthCm: Number(b.widthCm) || 9.0,
        heightCm: Number(b.heightCm) || 6.0,
        alignment: b.alignment || 'center',
        caption: String(b.caption || '').trim(),
        border: Boolean(b.border)
      });
    } else if (b.type === 'heading' && b.text) {
      result.push({
        type: 'paragraph',
        style: 'letterBody',
        alignment: normalizeAlignment(b.alignment) || 'left',
        spacingBefore: b.spacingBefore !== undefined ? b.spacingBefore : ptToTwips(8),
        spacingAfter: b.spacingAfter !== undefined ? b.spacingAfter : ptToTwips(4),
        runs: [{ text: String(b.text).trim(), bold: true, fontSizeHalfPt: 28 }]
      });
    } else if (b.type === 'subheading' && b.text) {
      result.push({
        type: 'paragraph',
        style: 'letterBody',
        alignment: normalizeAlignment(b.alignment) || 'left',
        spacingBefore: b.spacingBefore !== undefined ? b.spacingBefore : ptToTwips(6),
        spacingAfter: b.spacingAfter !== undefined ? b.spacingAfter : ptToTwips(3),
        runs: [{ text: String(b.text).trim(), bold: true, fontSizeHalfPt: 26 }]
      });
    } else if (b.type === 'list' && Array.isArray(b.items)) {
      const listStyle = normalizeListStyle(b.listStyle || b.typeStyle || '', b.ordered !== false);
      const startAt = Math.max(1, parseInt(b.startAt ?? 1, 10) || 1);
      result.push({
        type: 'list',
        ordered: listStyle !== 'bullet',
        listStyle,
        ...(startAt > 1 ? { startAt } : {}),
        items: b.items.map(it => [{ text: String(it) }])
      });
    } else if (b.type === 'table' && Array.isArray(b.rows) && b.rows.length > 0) {
      result.push({
        type: 'table',
        borderStyle: b.borderStyle || 'grid',
        headerRow: b.headerRow !== false,
        ...(b.headerShading !== undefined ? { headerShading: Boolean(b.headerShading) } : {}),
        ...(b.headerBold !== undefined ? { headerBold: Boolean(b.headerBold) } : {}),
        ...(Array.isArray(b.colWidthsPct) ? { colWidthsPct: b.colWidthsPct } : {}),
        rows: b.rows
      });
    } else if (b.type === 'paragraph') {
      const txt = String(b.text || '').trim();
      const spBefore = b.spacingBefore !== undefined
        ? b.spacingBefore
        : (b.spacingBeforePt !== undefined ? ptToTwips(b.spacingBeforePt) : undefined);
      const spAfter = b.spacingAfter !== undefined
        ? b.spacingAfter
        : (b.spacingAfterPt !== undefined ? ptToTwips(b.spacingAfterPt) : undefined);
      const fontHalfPt = b.fontSizeHalfPt || (b.fontSizePt ? Math.round(Number(b.fontSizePt) * 2) : undefined);
      const normAlign = normalizeAlignment(b.alignment);
      if (txt || spAfter || spBefore) {
        result.push({
          type: 'paragraph',
          style: 'letterBody',
          ...(normAlign ? { alignment: normAlign } : {}),
          ...(b.firstLineIndentCm !== undefined ? { firstLineIndentCm: Number(b.firstLineIndentCm) } : {}),
          ...(b.leftIndentCm !== undefined ? { leftIndentCm: Number(b.leftIndentCm) } : {}),
          ...(b.lineSpacing ? { lineSpacing: String(b.lineSpacing) } : {}),
          ...(spBefore !== undefined ? { spacingBefore: spBefore } : {}),
          ...(spAfter !== undefined ? { spacingAfter: spAfter } : {}),
          runs: Array.isArray(b.runs) && b.runs.length > 0
            ? b.runs
            : [{
                text: txt,
                ...(b.bold ? { bold: true } : {}),
                ...(b.italic ? { italic: true } : {}),
                ...(b.underline ? { underline: true } : {}),
                ...(fontHalfPt ? { fontSizeHalfPt: fontHalfPt } : {})
              }]
        });
      }
    } else if ((b.type === 'identityTable' || b.type === 'identity') && Array.isArray(b.rows)) {
      result.push({
        type: 'identityTable',
        rows: b.rows.map(r => ({
          label: r.label || '',
          value: (r.value || '').startsWith(':') ? r.value : `: ${r.value || ''}`
        }))
      });
    }
  }
  return result;
}

export async function polishMessyDocumentWithAi(messyText, options = {}) {
  const stateNow = store.getState();
  const baseSchool = options.schoolProfile || store.getSchoolProfile();
  const detectedUnit = options.targetUnitId
    || detectTargetUnitFromText(messyText, baseSchool?.unitId || 'smk');
  const school = resolveSchoolProfileForUnit(detectedUnit, baseSchool, stateNow.kopGallery || []);
  const dateStr = options.dateStr || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const kbSelection = store.getSmartAiReferencesForPrompt(String(messyText || '').slice(0, 600), 2);
  const staffDirectory = options.staffDirectory || store.getStaffDirectory();

  const userPrompt = buildPolisherUserPrompt({
    messyText,
    schoolName: school.schoolName,
    principalName: school.principalName,
    schoolCode: getSchoolCodeFromProfile(school),
    npsn: school.npsn,
    address: school.address,
    dateStr,
    staffDirectory,
    references: kbSelection.references,
    matchMode: kbSelection.matchMode,
    totalKnowledgeCount: kbSelection.totalKnowledgeCount
  });

  const rawJson = await callAiApi({
    prompt: userPrompt,
    systemPrompt: POLISHER_SYSTEM_PROMPT,
    preferredApiId: options.preferredApiId,
    signal: options.signal
  });

  const cleaned = cleanJsonOutput(rawJson);
  let parsed;
  try {
    parsed = JSON.parse(cleaned);
  } catch (err) {
    throw new Error('AI merespons tetapi format JSON perapihan tidak valid: ' + err.message);
  }
  const staffPatched = applyStaffMatchesToAiResult(
    { intent: 'create_letter', letterDraft: parsed },
    { userMessage: messyText, staffDirectory }
  );
  parsed = staffPatched?.letterDraft || parsed;

  const title = (parsed.letterTitle || parsed.title || 'SURAT DINAS SEKOLAH').trim();
  const rawNomor = (parsed.nomorSurat || '').trim();
  const schoolCode = getSchoolCodeFromProfile(school);
  const smartNomor = formatSmartNomorSurat({
    rawNomor,
    contextText: `${title} ${parsed.hal || ''} ${parsed.perihal || ''} ${messyText.slice(0, 300)}`,
    forcedTypeCode: parsed.kodeJenisSurat || '',
    schoolCode
  });

  const extractedSetup = extractPageSetupFromAiPayload(parsed, options);
  const resolvedSetup = extractedSetup ? extractedSetup.full : null;
  const resolvedPaper = resolvedSetup?.paperSize
    || (['a4', 'f4', 'letter', 'legal'].includes(String(parsed.paperSize || '').toLowerCase())
      ? String(parsed.paperSize).toLowerCase()
      : (options.paperSize || 'a4'));
  const resolvedOrientation = resolvedSetup?.orientation || options.orientation || 'portrait';
  const resolvedMargins = resolvedSetup?.margins || options.margins;
  const mergedOptions = resolvedSetup ? { ...options, ...resolvedSetup } : options;

  const letterTitleBlock = {
    type: 'letterTitle',
    title: title.toUpperCase(),
    nomor: `Nomor: ${smartNomor}`
  };
  if (parsed.hideMetaRecipient !== true) {
    const rawTujuan = String(parsed.tujuan || '').trim();
    const tujuanParts = rawTujuan
      ? rawTujuan.split(/\r?\n/).map(s => s.trim()).filter(Boolean)
      : [];
    const firstLine = tujuanParts[0] || '';
    const formattedFirst = firstLine
      ? (firstLine.toLowerCase().startsWith('yth') || firstLine.toLowerCase().startsWith('kepada') ? firstLine : `Yth. ${firstLine}`)
      : 'Yth. ...............';
    const normalizedParts = tujuanParts.length > 0 ? [formattedFirst, ...tujuanParts.slice(1)] : [formattedFirst];
    const hasDiTempatAlready = /\bdi\s+tempat\b/i.test(normalizedParts.join(' '));
    const hasKepadaPrefix = /^kepada\b/i.test(normalizedParts[0] || '');
    const cleanRecipientLines = [
      ...(hasKepadaPrefix ? [] : ['Kepada']),
      ...normalizedParts,
      ...(hasDiTempatAlready ? [] : ['Di Tempat'])
    ];
    letterTitleBlock.metaRecipient = {
      metaRows: [
        { label: 'Sifat', value: parsed.sifat || 'Penting' },
        { label: 'Perihal', value: parsed.hal || parsed.perihal || 'Undangan Rapat' }
      ],
      recipientLines: cleanRecipientLines
    };
  }

  const docModel = {
    targetUnitId: school.unitId,
    meta: {
      title: adaptTextForSchoolUnit(title, school.unitId),
      author: school.schoolName || 'SMK IT Al-Hawari',
      year: new Date().getFullYear().toString()
    },
    profile: resolvedPaper === 'f4' ? 'suratDinasF4' : 'suratDinas',
    paperSize: resolvedPaper,
    orientation: resolvedOrientation,
    customMargins: resolvedMargins,
    ...(resolvedSetup ? { pageSetup: resolvedSetup } : {}),
    letterData: {
      templateId: 'surat_polisher',
      schoolProfile: school,
      formData: {
        nomorSurat: smartNomor,
        judulSurat: title
      },
      options: mergedOptions,
      aiLearningMeta: {
        matchMode: kbSelection.matchMode,
        matchedTitle: kbSelection.topReference?.title || null,
        matchedMaster: Boolean(kbSelection.topReference?.isMasterTemplate)
      }
    },
    blocks: [
      {
        type: 'letterKop',
        school
      },
      letterTitleBlock,
      ...convertAiBlocksToDocumentBlocks(parsed.blocks)
    ]
  };

  // Tanda tangan
  if (parsed.hideSignature !== true) {
    const sig = parsed.signer || {};
    docModel.blocks.push({
      type: 'letterSignature',
      city: sig.city || school.city || 'Garut',
      date: sig.date || parsed.tanggalSurat || dateStr,
      title: sig.title || school.principalTitle || 'Kepala Sekolah',
      name: sig.name || school.principalName || 'Dian Nurhamdani, S.Pd.',
      nip: sig.nip && sig.nip !== '-' ? sig.nip : (school.principalNip || '-')
    });
  }

  return docModel;
}

/**
 * Mengedit, menambahkan data, atau memperbaiki kata/kalimat pada dokumen yang sedang terbuka di lembar kerja
 * berdasarkan instruksi prompt pengguna (bukan membuat dari awal).
 * @param {object} currentSnapshot Snapshot isi kanvas saat ini
 * @param {string} userInstruction Instruksi penambahan/perbaikan dari pengguna
 * @param {object} [options]
 * @returns {Promise<object>} Hasil edit JSON terstruktur
 */
export async function editDocumentWithAi(currentSnapshot, userInstruction, options = {}) {
  const stateNow = store.getState();
  const baseSchool = options.schoolProfile || store.getSchoolProfile();
  const snapText = [
    currentSnapshot?.letterTitle || '',
    currentSnapshot?.nomorSurat || '',
    currentSnapshot?.signer?.name || ''
  ].join(' ');
  const detectedUnit = options.targetUnitId
    || detectTargetUnitFromText(userInstruction, detectTargetUnitFromText(snapText, baseSchool?.unitId || 'smk'));
  const school = resolveSchoolProfileForUnit(detectedUnit, baseSchool, stateNow.kopGallery || []);
  const dateStr = options.dateStr || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const staffDirectory = options.staffDirectory || store.getStaffDirectory();
  const allowLayoutRestructure = options.allowLayoutRestructure !== undefined
    ? Boolean(options.allowLayoutRestructure)
    : shouldAllowLayoutRestructure(userInstruction);

  const userPrompt = buildEditorUserPrompt({
    currentSnapshot,
    userInstruction,
    schoolName: school.schoolName,
    principalName: school.principalName,
    schoolCode: getSchoolCodeFromProfile(school),
    dateStr,
    staffDirectory,
    allowLayoutRestructure
  });

  const rawJson = await callAiApi({
    prompt: userPrompt,
    systemPrompt: EDITOR_SYSTEM_PROMPT,
    preferredApiId: options.preferredApiId,
    signal: options.signal
  });

  const cleaned = cleanJsonOutput(rawJson);
  let parsed;
  try {
    parsed = JSON.parse(cleaned);
  } catch (err) {
    throw new Error('AI merespons tetapi format JSON hasil edit tidak valid: ' + err.message);
  }

  const patchedEdit = applyStaffMatchesToAiResult(
    { intent: 'edit_letter', editPlan: parsed },
    { userMessage: userInstruction, staffDirectory }
  );
  return patchedEdit?.editPlan || parsed;
}

const VALID_INCOMING_KATEGORI = [
  'Undangan',
  'Dinas / Edaran',
  'Permohonan',
  'Laporan',
  'SK / Keputusan',
  'Lainnya'
];

function normalizeScannedDateIso(rawDate = '') {
  const s = String(rawDate || '').trim();
  if (!s) return '';
  const iso = s.match(/\b(20\d{2}|19\d{2})-(\d{1,2})-(\d{1,2})\b/);
  if (iso) {
    return `${iso[1]}-${String(Number(iso[2])).padStart(2, '0')}-${String(Number(iso[3])).padStart(2, '0')}`;
  }
  const dmy = s.match(/\b(\d{1,2})[\/\-](\d{1,2})[\/\-](20\d{2}|19\d{2})\b/);
  if (dmy) {
    return `${dmy[3]}-${String(Number(dmy[2])).padStart(2, '0')}-${String(Number(dmy[1])).padStart(2, '0')}`;
  }
  const months = {
    januari: '01', jan: '01', februari: '02', feb: '02', maret: '03', mar: '03',
    april: '04', apr: '04', mei: '05', juni: '06', jun: '06', juli: '07', jul: '07',
    agustus: '08', agu: '08', september: '09', sep: '09', oktober: '10', okt: '10',
    november: '11', nov: '11', desember: '12', des: '12'
  };
  const idMatch = s.toLowerCase().match(/(\d{1,2})\s+([a-z]+)\s+(20\d{2}|19\d{2})/);
  if (idMatch && months[idMatch[2]]) {
    return `${idMatch[3]}-${months[idMatch[2]]}-${String(Number(idMatch[1])).padStart(2, '0')}`;
  }
  return '';
}

function matchIncomingCategory(rawCat = '') {
  const c = String(rawCat || '').toLowerCase();
  if (c.includes('undangan')) return 'Undangan';
  if (c.includes('edaran') || c.includes('dinas') || c.includes('pemberitahuan')) return 'Dinas / Edaran';
  if (c.includes('permohonan') || c.includes('izin') || c.includes('bantuan')) return 'Permohonan';
  if (c.includes('laporan')) return 'Laporan';
  if (c.includes('keputusan') || /\bsk\b/.test(c)) return 'SK / Keputusan';
  return VALID_INCOMING_KATEGORI.find(k => k.toLowerCase() === c) || 'Lainnya';
}

/**
 * Memindai foto / gambar / berkas PDF Surat Masuk menggunakan AI Vision (OCR)
 * dan mengekstrak metadata terstruktur siap pakai ke form Surat Masuk.
 */
export async function scanIncomingLetterWithAi({ dataUrl = '', mimeType = '', fileName = '', signal } = {}) {
  const raw = String(dataUrl || '');
  const base64Idx = raw.indexOf(';base64,');
  const base64Data = base64Idx >= 0 ? raw.slice(base64Idx + 8) : raw;
  const resolvedMime = mimeType || (base64Idx >= 0 ? raw.slice(5, base64Idx) : 'image/jpeg');

  if (!base64Data) {
    throw new Error('Berkas kosong atau belum dimuat untuk pemindaian AI.');
  }

  const systemPrompt = `
Kamu adalah mesin OCR administrasi persuratan sekolah Indonesia yang sangat teliti.
Tugasmu membaca gambar atau PDF surat masuk yang dilampirkan lalu mengembalikan HANYA objek JSON murni tanpa markdown.
Skema wajib:
{
  "namaSurat": "Judul/perihal singkat resmi dari surat masuk (maks 100 karakter)",
  "pengirim": "Nama instansi / dinas / lembaga / orang pengirim surat",
  "nomorSuratAsli": "Nomor surat persis seperti tertulis di kop/kepala surat, atau kosong jika tidak terbaca",
  "tanggalSurat": "YYYY-MM-DD (tanggal yang tertulis di surat, kosong jika tidak terbaca)",
  "kategori": "Undangan | Dinas / Edaran | Permohonan | Laporan | SK / Keputusan | Lainnya",
  "catatan": "Ringkasan isi utama / tanggal kegiatan / tindak lanjut yang diminta (1 kalimat singkat)"
}
Jangan mengarang data yang tidak terlihat di dokumen; kosongkan string jika tidak ada.
`.trim();

  const prompt = `Pindai dokumen surat masuk berikut (${fileName || 'dokumen'}) dan ekstrak metadata sesuai skema JSON.`.trim();

  const rawJson = await callAiApi({
    prompt,
    systemPrompt,
    signal,
    attachments: [{ mimeType: resolvedMime, base64Data }],
    preferGeminiForMultimodal: true
  });

  const parsed = JSON.parse(cleanJsonOutput(rawJson) || '{}');
  return {
    namaSurat: String(parsed.namaSurat || '').trim().slice(0, 180),
    pengirim: String(parsed.pengirim || '').trim().slice(0, 160),
    nomorSuratAsli: String(parsed.nomorSuratAsli || '').trim().slice(0, 120),
    tanggalSurat: normalizeScannedDateIso(parsed.tanggalSurat || ''),
    kategori: matchIncomingCategory(parsed.kategori || ''),
    catatan: String(parsed.catatan || '').trim().slice(0, 280)
  };
}

/**
 * Menganalisa struktur Excel/CSV yang diunggah menggunakan AI untuk merancang surat & format tabel dinamis Mail Merge.
 */
export async function analyzeSpreadsheetForMailMergeWithAi({
  headers = [],
  sampleRows = [],
  sheetName = 'Sheet1',
  totalRows = 0,
  userGoal = '',
  schoolProfile = {},
  currentTemplate = null,
  signal = null
} = {}) {
  const cleanHeaders = Array.isArray(headers) ? headers.filter(Boolean) : [];
  if (cleanHeaders.length === 0) {
    throw new Error('Header kolom Excel kosong, tidak dapat dianalisa AI.');
  }

  const fallback = currentTemplate || heuristicAnalyzeColumns(cleanHeaders, sampleRows);
  const compactSamples = (sampleRows || []).slice(0, 6).map((row) => {
    const cleanObj = {};
    for (const h of cleanHeaders) {
      cleanObj[h] = row?.[h] ?? '';
    }
    return cleanObj;
  });

  const systemPrompt = `
Kamu adalah arsitek sistem persuratan dinas & keuangan sekolah Indonesia (SMP IT Al-Hawari & SMK IT Al-Hawari).
Tugasmu menganalisa header & contoh baris data Excel lalu merancang konfigurasi SURAT KHUSUS / MAIL MERGE MASSAL beserta SKEMA TABEL DINAMIS yang TIDAK TERKUNCI (fleksibel menyesuaikan isi data Excel & kebutuhan pengguna).
Kembalikan HANYA JSON valid (tanpa markdown codefence) dengan skema berikut:
{
  "analysisNote": "Penjelasan singkat (1-2 kalimat) tentang struktur Excel yang terbaca & alasan pemilihan jenis tabel",
  "letterTitle": "JUDUL SURAT KAPITAL RESMI, mis. SURAT PEMBERITAHUAN TAGIHAN KEUANGAN",
  "kodeJenisSurat": "KEU | BOS | PIP | BEAS | PPDB | SKL | SKKB | MUT | PBR | UND | KET | PGL | SP | PKL | KUR | KES | KEP | PRM | REK | SERT | SPPD | GTK | IZIN | KWT",
  "unitMode": "auto | smk | smp",
  "useMetaRecipient": true,
  "sifat": "Penting | Segera | Biasa",
  "lampiran": "-",
  "halTemplate": "Perihal surat boleh pakai placeholder {{NamaKolom}}",
  "tujuanTemplate": "Kepada Yth... baris per baris pakai \\n dan placeholder {{NamaKolom}}",
  "recipientField": "Nama PERSIS salah satu header untuk nama utama penerima/siswa",
  "groupByField": "Kosong '' jika 1 baris = 1 surat, atau nama PERSIS kolom kunci (mis. Nama_Siswa / NIS) jika 1 penerima memiliki banyak baris item di Excel",
  "openingText": "Paragraf pembuka resmi (bisa beberapa paragraf dipisah \\n) menggunakan placeholder persis {{Header}} atau {{rupiah:Header}}",
  "closingText": "Paragraf penutup resmi (bisa beberapa paragraf dipisah \\n) menggunakan placeholder jika relevan",
  "tableConfig": {
    "mode": "breakdown_rows | columns_grid | identity_kv | none",
    "sourceMode": "columns | grouped_rows",
    "borderStyle": "grid | sppd | none",
    "colNoHeader": "No",
    "colLabelHeader": "Judul kolom uraian/item (mis. Jenis Biaya / Mata Pelajaran / Rincian)",
    "colValueHeader": "Judul kolom nominal/nilai (mis. Nominal Tagihan / Jumlah / Nilai)",
    "colNoteHeader": "Judul kolom keterangan (mis. Keterangan / Status)",
    "showNoCol": true,
    "showNoteCol": true,
    "skipZeroOrEmpty": true,
    "showTotalRow": true,
    "totalLabel": "JUMLAH TOTAL",
    "totalField": "Nama persis kolom Total di Excel jika ada, atau '' agar dihitung otomatis",
    "breakdownItems": [
      { "label": "Label baris yang rapi", "field": "Nama_Kolom_Persis_Di_Excel", "format": "currency | number | text", "note": "teks atau {{Kolom_Catatan}}" }
    ],
    "columns": [
      { "header": "Judul Kolom", "field": "Nama_Kolom_Persis", "valueTemplate": "{{Nama_Kolom_Persis}}", "format": "currency | number | text", "align": "left | center | right" }
    ],
    "identityRows": [
      { "label": "Label Identitas/Info", "valueTemplate": "{{Nama_Kolom_Persis}}", "format": "text | currency" }
    ]
  }
}

ATURAN PENTING PEMILIHAN TABEL (TIDAK BOLEH SALAH):
1. Semua placeholder WAJIB memakai nama header PERSIS dari daftar Header Excel: {{${cleanHeaders.join('}}, {{')}}}.
2. Pilih "breakdown_rows" (dengan sourceMode="columns") jika 1 baris = 1 siswa tetapi terdapat beberapa kolom rincian item/biaya (contoh: SPP, Uang_Gedung, Biaya_PKL, Seragam). Kolom Total jangan dimasukkan ke breakdownItems melainkan ke totalField!
3. Pilih "columns_grid" (dengan sourceMode="grouped_rows" & groupByField terisi) jika 1 penerima memiliki BEBERAPA baris berulang di Excel (misalnya 1 siswa muncul 3 baris untuk item tagihan berbeda atau beberapa mata pelajaran).
4. Pilih "columns_grid" (sourceMode="columns") jika pengguna meminta tabel horizontal biasa dari kolom-kolom Excel pilihan.
5. Pilih "identity_kv" jika isi Excel adalah undangan/pemanggilan/biodata yang cocok ditampilkan sebagai tabel "Label : Nilai" rapi tanpa garis.
6. Format mata uang/uang WAJIB memakai format="currency" (untuk breakdownItems/columns) atau {{rupiah:NamaKolom}} di dalam teks paragraf.
7. Deteksi jika Excel berisi kelas SMP (VII/VIII/IX/7/8/9) vs SMK (X/XI/XII/10/11/12/DKV/MM/ATPH/DPIB) -> gunakan unitMode="auto" jika campuran atau sesuai mayoritas data.
`.trim();

  const prompt = `
Nama Sheet Excel: ${sheetName} (${totalRows} baris total)
Unit Sekolah Aktif Operator: ${schoolProfile.schoolName || 'SMK IT Al-Hawari'} (${schoolProfile.unitId || 'smk'})
Keinginan / Arahan Khusus Pengguna: ${userGoal ? userGoal.trim() : 'Analisa otomatis terbaik sesuai isi Excel (buatkan judul, paragraf resmi, dan format tabel yang paling tepat dan lengkap).'}

Daftar Header Kolom Excel:
${JSON.stringify(cleanHeaders)}

Contoh Data (${compactSamples.length} baris pertama):
${JSON.stringify(compactSamples, null, 2)}

Rancang konfigurasi JSON Mail Merge terbaik untuk data ini.
`.trim();

  const validator = (obj) => {
    const errs = [];
    if (!obj || typeof obj !== 'object') errs.push('Hasil harus berupa JSON objek.');
    if (!obj?.letterTitle || typeof obj.letterTitle !== 'string') errs.push('letterTitle wajib diisi.');
    if (!obj?.tableConfig || typeof obj.tableConfig !== 'object') errs.push('tableConfig wajib ada.');
    return { valid: errs.length === 0, errors: errs };
  };

  const parsed = await callAiWithValidation({
    prompt,
    systemPrompt,
    validator,
    signal
  });

  return normalizeAiMailMergeResult(parsed, cleanHeaders, fallback);
}

/**
 * Memetakan kolom Excel ({{Nama_Kolom}} / {{rupiah:Kolom}} / [[TABEL_MAIL_MERGE]]) langsung ke
 * HTML kanvas Word Pro / Gudang Surat dengan payload ringan (tanpa base64) & cepat + sinkron tabel Excel otomatis.
 */
export async function mapPlaceholdersToCanvasTemplateWithAi({
  masterHtml = '',
  headers = [],
  sampleRows = [],
  userGoal = '',
  currentTemplate = null,
  signal = null
} = {}) {
  const cleanHtml = String(masterHtml || '').trim();
  const cleanHeaders = Array.isArray(headers) ? headers.filter(Boolean) : [];
  if (!cleanHtml || cleanHeaders.length === 0) {
    throw new Error('Template kanvas dan daftar kolom Excel wajib tersedia.');
  }

  const localResult = heuristicMapCanvasWithExcel({
    masterHtml: cleanHtml,
    headers: cleanHeaders,
    sampleRows,
    currentTemplate,
    preserveExistingTable: true
  });

  const { maskedHtml, maskMap, detailTable, existingTables = [] } = extractAndMaskCanvasForAi(cleanHtml);
  const hasExistingTable = existingTables.length > 0 && !/\[\[TABEL_MAIL_MERGE\]\]/i.test(cleanHtml);
  const compactHtml = maskedHtml.length > 9000 ? `${maskedHtml.slice(0, 9000)}\n<!-- truncated -->` : maskedHtml;
  const compactSamples = (sampleRows || []).slice(0, 3).map((row) => {
    const obj = {};
    for (const h of cleanHeaders) obj[h] = row?.[h] ?? '';
    return obj;
  });

  const systemPrompt = `
Kamu adalah mesin pemetaan Mail Merge HTML yang super cerdas & presisi untuk surat resmi sekolah Indonesia.
DILARANG KERAS menulis ulang HTML penuh atau MEMBUAT TABEL BARU jika kanvas sudah memiliki contoh tabel!
Tugasmu adalah MENIMPA LANGSUNG (in-place) sel-sel pada tabel yang sudah ada serta teks contoh di paragraf menggunakan tag kolom Excel yang paling presisi, sehingga tata letak, lebar kolom, garis border, font, kop, catatan kaki, dan tanda tangan asli tetap utuh 100%.

Kembalikan HANYA JSON valid:
{
  "recipientField": "Nama PERSIS 1 header Excel untuk nama penerima/siswa",
  "groupByField": "Kosong '' jika 1 baris = 1 surat, atau nama kolom pengelompokan jika 1 siswa punya banyak baris",
  "useDynamicTable": false,
  "textReplacements": [
    { "find": "Teks contoh persis di luar tabel (mis. AHMAD FAHRI atau XII ATPH)", "replace": "{{Header}} atau {{rupiah:Header}}" }
  ],
  "cellMappings": [
    { "tableIndex": 0, "rowIndex": 1, "colIndex": 2, "replace": "{{rupiah:Header}} atau {{Header}}" }
  ],
  "tableConfig": {
    "mode": "breakdown_rows | columns_grid | identity_kv | none",
    "sourceMode": "columns | grouped_rows",
    "borderStyle": "grid | sppd | none",
    "colNoHeader": "No",
    "colLabelHeader": "Jenis Biaya / Uraian",
    "colValueHeader": "Nominal",
    "colNoteHeader": "Keterangan",
    "showNoCol": true,
    "showNoteCol": false,
    "skipZeroOrEmpty": true,
    "showTotalRow": true,
    "totalLabel": "JUMLAH TOTAL TAGIHAN",
    "totalField": "Nama PERSIS kolom Total di Excel jika ada, atau ''",
    "breakdownItems": [
      { "label": "Label baris rapi", "field": "Header_Persis_Di_Excel", "format": "currency | number | text", "note": "" }
    ],
    "columns": [
      { "header": "Judul Kolom", "field": "Header_Persis", "valueTemplate": "{{Header_Persis}}", "format": "currency | number | text", "align": "left | center | right" }
    ]
  },
  "analysisNote": "Penjelasan singkat (1 kalimat) tabel & kolom apa saja yang berhasil dipetakan in-place"
}

ATURAN WAJIB (SANGAT KETAT):
1. Header Excel yang valid HANYA: {{${cleanHeaders.join('}}, {{')}}}. Dilarang mengarang nama kolom yang tidak ada di daftar ini!
2. Untuk angka uang/biaya/tagihan/nominal/total, WAJIB pakai {{rupiah:Header}} dan format="currency".
3. JIKA KANVAS SUDAH MEMILIKI TABEL CONTOH (daftar existingTables tidak kosong):
   - WAJIB set "useDynamicTable": false! JANGAN mengganti tabel menjadi [[TABEL_MAIL_MERGE]] dan JANGAN membuat tabel baru!
   - WAJIB petakan setiap sel nilai pada tabel yang sudah ada memakai "cellMappings" (tableIndex, rowIndex, colIndex) agar menimpa langsung di dalam tabel asli pengguna (termasuk tabel identitas Nama/Kelas/NIS, tabel rincian biaya/nilai, dan baris Jumlah/Total).
   - Tetap isi tableConfig.breakdownItems & totalField secara lengkap agar jika ada kolom biaya Excel tambahan otomatis disisipkan rapi di DALAM tabel yang sama (tepat sebelum baris Total) tanpa pernah membuat tabel kedua.
4. Hanya set "useDynamicTable": true jika kanvas memang BELUM memiliki tabel contoh atau sudah eksplisit menggunakan [[TABEL_MAIL_MERGE]].
5. Jangan memasukkan teks dari blok tanda tangan / Catatan ke textReplacements bila bukan data penerima/siswa.
`.trim();

  const prompt = `
Arahan pengguna: ${userGoal || 'Petakan seluruh tag Excel secara presisi langsung menimpa tabel & teks yang sudah ada tanpa membuat tabel baru.'}
Header Excel: ${JSON.stringify(cleanHeaders)}
Contoh 3 baris data: ${JSON.stringify(compactSamples)}
Daftar tabel yang SUDAH ADA di kanvas (${existingTables.length} tabel — WAJIB ditimpa in-place, JANGAN buat tabel baru):
${existingTables.length > 0 ? JSON.stringify(existingTables, null, 2) : 'tidak ada tabel di kanvas'}
Info tabel rincian: ${detailTable ? JSON.stringify({ kind: detailTable.kind, headers: detailTable.headers, totalLabel: detailTable.totalLabel }) : 'tidak ada'}

Teks/HTML kanvas ringkas:
${compactHtml}
`.trim();

  try {
    const rawText = await callAiApi({
      prompt,
      systemPrompt,
      signal,
      timeoutMs: 14000
    });
    const parsed = JSON.parse(cleanJsonOutput(rawText) || '{}');
    if (!parsed || typeof parsed !== 'object') {
      return localResult;
    }

    let resolvedTableCfg = localResult.tableConfig;
    if (parsed.tableConfig && typeof parsed.tableConfig === 'object') {
      const normalizedFromAi = normalizeAiMailMergeResult(
        {
          letterTitle: currentTemplate?.letterTitle || 'SURAT PEMBERITAHUAN',
          recipientField: parsed.recipientField || localResult.recipientField,
          groupByField: parsed.groupByField ?? localResult.groupByField,
          tableConfig: parsed.tableConfig
        },
        cleanHeaders,
        currentTemplate || heuristicAnalyzeColumns(cleanHeaders, sampleRows)
      );
      resolvedTableCfg = normalizedFromAi.template.tableConfig;
    }

    // Jika kanvas SUDAH memiliki contoh tabel (bukan [[TABEL_MAIL_MERGE]]), SELALU timpa in-place!
    const preserveExistingTable = hasExistingTable;
    const useDyn = preserveExistingTable
      ? false
      : (parsed.useDynamicTable !== undefined
          ? Boolean(parsed.useDynamicTable)
          : (Boolean(detailTable) && (resolvedTableCfg?.mode === 'breakdown_rows' || resolvedTableCfg?.mode === 'columns_grid')));

    const aiReplacements = Array.isArray(parsed.textReplacements) ? parsed.textReplacements : [];
    const aiCellMappings = Array.isArray(parsed.cellMappings) ? parsed.cellMappings : [];
    const patchedHtml = applyCanvasMappingPatch({
      maskedHtml,
      maskMap,
      textReplacements: aiReplacements,
      cellMappings: aiCellMappings,
      headers: cleanHeaders,
      sampleRows,
      useDynamicTable: useDyn,
      preserveExistingTable,
      tableConfig: resolvedTableCfg,
      syncNomor: currentTemplate?.autoSyncNomor !== false
    });

    const finalHtml = patchedHtml.trim().length >= 20 ? patchedHtml : localResult.html;

    return {
      html: finalHtml,
      recipientField: String(parsed.recipientField || localResult.recipientField || cleanHeaders[0] || '').trim(),
      groupByField: String(parsed.groupByField ?? localResult.groupByField ?? '').trim(),
      tableConfig: resolvedTableCfg,
      analysisNote: String(parsed.analysisNote || localResult.analysisNote).trim()
    };
  } catch (err) {
    if (signal && signal.aborted) throw err;
    console.warn('[AI Petakan Placeholder] Menggunakan pemetaan pintar lokal instan karena AI gagal/lambat:', err.message);
    return {
      ...localResult,
      analysisNote: `${localResult.analysisNote} (Mode cepat lokal)`
    };
  }
}

/**
 * Menjalankan Pindai OCR Vision & Analisa Struktur Mendalam untuk lampiran (PDF scan/teks, Gambar, DOCX, Excel, PPTX)
 */
export async function runAiDocumentOcr({
  attachments = [],
  instruction = '',
  preferredApiId = null,
  signal
} = {}) {
  const safeAtts = Array.isArray(attachments) ? attachments.filter(Boolean) : [];
  if (safeAtts.length === 0) {
    throw new Error('Tidak ada lampiran dokumen atau gambar untuk dipindai OCR.');
  }

  const extractedContext = formatAttachmentsExtractionContext(safeAtts, {
    maxCharsPerFile: 20000,
    maxTotalChars: 45000
  });

  const systemPrompt = `
Kamu adalah mesin OCR Vision & Analisa Dokumen Administrasi Sekolah tingkat lanjut (akurat membaca PDF hasil pindai, foto/tangkapan layar surat, tabel nilai/keuangan, dokumen Word/Excel/PPTX).
Kembalikan HANYA JSON valid (tanpa bungkus markdown) dengan skema berikut:
{
  "documentType": "Jenis dokumen (mis. Surat Undangan / Nota / SK / Proposal / Laporan / Formulir)",
  "title": "Judul atau perihal dokumen terdeteksi",
  "summary": "Ringkasan eksekutif isi dokumen dalam Bahasa Indonesia baku (2-5 kalimat)",
  "extractedText": "Salinan teks lengkap hasil OCR yang terbaca rapi paragraf demi paragraf dan tabel dalam format teks/markdown",
  "keyPoints": ["Poin penting 1", "Poin penting 2"],
  "tablesSummary": "Ringkasan data tabel atau rincian item jika ada, atau '-' jika tidak ada",
  "datesAndNumbers": ["Nomor surat, tanggal penting, nominal uang, NIP, atau batas waktu yang terdeteksi"],
  "suggestedActions": ["Tindak lanjut yang disarankan, mis. Buat surat balasan / Buat Surat Tugas"]
}
ATURAN KERAS:
- Baca teks gambar/scan huruf demi huruf dengan teliti; pertahankan angka, nomor surat, nama orang, gelar, jabatan, dan tanggal persis aslinya.
- Jika teks lokal sudah terekstrak pada konteks, gabungkan dan sempurnakan pembacaannya tanpa menghilangkan data apa pun.
`.trim();

  const userPrompt = `
${instruction ? `Arahan khusus pengguna: ${instruction}\n` : ''}Jumlah berkas: ${safeAtts.length} (${safeAtts.map((a) => `${a.name || 'berkas'} [${a.mimeType || 'file'}]`).join(', ')}).

${extractedContext ? `DATA EKSTRAKSI AWAL:\n${extractedContext}\n` : ''}
Lakukan Pindai OCR Vision & analisa dokumen secara tuntas, lalu kembalikan JSON sesuai skema.
`.trim();

  const hasVisualAssets = safeAtts.some((a) =>
    a?.needsOcr || (Array.isArray(a?.ocrImages) && a.ocrImages.length > 0) || Boolean(a?.base64Data)
  );

  const rawText = await callAiApi({
    prompt: userPrompt,
    systemPrompt,
    preferredApiId,
    attachments: safeAtts,
    preferGeminiForMultimodal: hasVisualAssets,
    timeoutMs: 55000,
    maxOutputTokens: 8192,
    signal
  });

  let parsed = {};
  try {
    parsed = JSON.parse(cleanJsonOutput(rawText));
  } catch (_) {
    parsed = {
      documentType: 'Dokumen Hasil Pindai',
      title: safeAtts[0]?.name || 'Dokumen',
      summary: String(rawText || '').trim().slice(0, 800),
      extractedText: String(rawText || '').trim(),
      keyPoints: [],
      tablesSummary: '-',
      datesAndNumbers: [],
      suggestedActions: []
    };
  }

  return {
    documentType: String(parsed.documentType || 'Dokumen').trim(),
    title: String(parsed.title || safeAtts[0]?.name || 'Hasil Pindai OCR').trim(),
    summary: String(parsed.summary || '').trim(),
    extractedText: String(parsed.extractedText || '').trim(),
    keyPoints: Array.isArray(parsed.keyPoints) ? parsed.keyPoints.map((x) => String(x || '').trim()).filter(Boolean) : [],
    tablesSummary: String(parsed.tablesSummary || '-').trim(),
    datesAndNumbers: Array.isArray(parsed.datesAndNumbers) ? parsed.datesAndNumbers.map((x) => String(x || '').trim()).filter(Boolean) : [],
    suggestedActions: Array.isArray(parsed.suggestedActions) ? parsed.suggestedActions.map((x) => String(x || '').trim()).filter(Boolean) : []
  };
}
