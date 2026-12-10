/**
 * tests/vaultAndGallery.test.js - Unit Test Gudang API & Gudang Kop Surat
 */

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { 
  normalizeGeminiModel, 
  normalizeGroqModel,
  cleanJsonOutput, 
  extractSuggestedGeminiModel, 
  LATEST_GEMINI_DEFAULT_MODEL,
  LATEST_GROQ_DEFAULT_MODEL,
  STABLE_GEMINI_CANDIDATES
} from '../js/ai/client.js';
import {
  store,
  getBuiltinSystemKey,
  isUsingBuiltinSystemKey,
  getBuiltinFallbackConfigs
} from '../js/state.js';
import { DEFAULT_KOP_GALLERY } from '../js/letters/defaultKop.js';

test('Gudang API: Normalisasi model Gemini untuk mencegah 404 dan model omni limit 0', () => {
  // Model yang sering 404 atau omni berlimit 0 dialihkan otomatis ke model stabil tercepat (gemini-3.5-flash-lite)
  assert.equal(normalizeGeminiModel('gemini-1.5-pro'), 'gemini-3.5-flash-lite');
  assert.equal(normalizeGeminiModel('gemini-2.0-flash'), 'gemini-3.5-flash-lite');
  assert.equal(normalizeGeminiModel('gemini-pro'), 'gemini-3.5-flash-lite');
  assert.equal(normalizeGeminiModel('gemini-omni-flash-preview'), 'gemini-3.5-flash-lite');
  assert.equal(normalizeGeminiModel(''), 'gemini-3.5-flash-lite');

  // Model stabil GA dipertahankan
  assert.equal(normalizeGeminiModel('gemini-3.5-flash-lite'), 'gemini-3.5-flash-lite');
  assert.equal(normalizeGeminiModel('gemini-2.5-flash'), 'gemini-2.5-flash');
  assert.equal(normalizeGeminiModel('gemini-1.5-flash'), 'gemini-1.5-flash');
  assert.equal(normalizeGeminiModel('gemini-3.8-flash'), 'gemini-3.8-flash');
  assert.equal(normalizeGeminiModel('models/gemini-3.5-flash-lite'), 'gemini-3.5-flash-lite');

  // Pastikan kandidat pertama adalah Flash-Lite ber-RPM 15 (instan)
  assert.equal(STABLE_GEMINI_CANDIDATES[0], 'gemini-3.5-flash-lite');
  assert.equal(LATEST_GEMINI_DEFAULT_MODEL, 'gemini-3.5-flash-lite');
});

test('Gudang API: Normalisasi model Groq (llama-3.3-70b-versatile dialihkan ke openai/gpt-oss-120b)', () => {
  assert.equal(normalizeGroqModel('llama-3.3-70b-versatile'), 'openai/gpt-oss-120b');
  assert.equal(normalizeGroqModel('llama-3.1-8b-instant'), 'openai/gpt-oss-120b');
  assert.equal(normalizeGroqModel(''), 'openai/gpt-oss-120b');
  assert.equal(normalizeGroqModel('openai/gpt-oss-120b'), 'openai/gpt-oss-120b');
  assert.equal(normalizeGroqModel('qwen/qwen3.8-27b'), 'qwen/qwen3.8-27b');
});

test('Gudang API: Ekstraksi model rekomendasi dari pesan error Google (Self-Healing)', () => {
  const errMsg = 'This model models/gemini-2.0-flash is no longer available. Please update your code to use models/gemini-3.8-flash for the latest features and improvements.';
  const extracted = extractSuggestedGeminiModel(errMsg);
  assert.equal(extracted, 'gemini-3.8-flash');
});

test('Klien AI: Membersihkan pembungkus markdown JSON code fences', () => {
  const rawWithFence = '```json\n{"letterTitle": "SURAT TUGAS", "nomorSurat": "001/SMK/2026"}\n```';
  assert.equal(cleanJsonOutput(rawWithFence), '{"letterTitle": "SURAT TUGAS", "nomorSurat": "001/SMK/2026"}');

  const rawGenericFence = '```\n{"valid": true}\n```';
  assert.equal(cleanJsonOutput(rawGenericFence), '{"valid": true}');

  const plainJson = '{"letterTitle": "SURAT DINAS"}';
  assert.equal(cleanJsonOutput(plainJson), '{"letterTitle": "SURAT DINAS"}');
});

test('Gudang API: Menambah, mengaktifkan, memperbarui, dan menghapus kunci API multi-provider', () => {
  const initialCount = store.getApiVault().length;
  assert.ok(initialCount >= 4, 'Harus menyediakan preset awal (Gemini, Groq, DeepSeek, Qwen)');

  // 1. Tambah entri baru (Groq Cadangan)
  store.addApiVaultEntry({
    id: 'groq-cadangan-1',
    label: 'Groq Cadangan Kantor',
    provider: 'groq',
    model: 'llama-3.3-70b-versatile',
    apiKey: 'gsk_test1234567890',
    baseUrl: 'https://api.groq.com/openai/v1',
    isActive: true
  });

  const updatedVault = store.getApiVault();
  assert.equal(updatedVault.length, initialCount + 1);

  const activeApi = store.getActiveApi();
  assert.equal(activeApi.id, 'groq-cadangan-1');
  assert.equal(activeApi.provider, 'groq');

  // 2. Perbarui model atau label
  store.updateApiVaultEntry('groq-cadangan-1', {
    label: 'Groq Cadangan Kantor (Updated)'
  });
  const updatedEntry = store.getApiVault().find(v => v.id === 'groq-cadangan-1');
  assert.equal(updatedEntry.label, 'Groq Cadangan Kantor (Updated)');

  // 3. Hapus entri
  store.removeApiVaultEntry('groq-cadangan-1');
  const finalVault = store.getApiVault();
  assert.equal(finalVault.length, initialCount);
  assert.equal(finalVault.some(v => v.id === 'groq-cadangan-1'), false);
});

test('Gudang Kop Surat: Tersedia template bawaan dan mendukung penambahan kop kustom', () => {
  const gallery = store.getKopGallery();
  assert.ok(gallery.length >= 3, 'Koleksi kop surat bawaan harus ada minimal 3 template');

  const smkKop = gallery.find(k => k.id === 'kop-smk-dinas');
  assert.ok(smkKop, 'Template kop SMK Dinas harus tersedia');
  assert.ok(smkKop.dataUrl.startsWith('data:image/'), 'Data URL kop harus berformat gambar');

  // Tambah kop kustom
  const newKop = store.addKopGalleryEntry({
    name: 'Kop Yayasan Bina Bangsa',
    dataUrl: 'data:image/svg+xml;utf-8,<svg></svg>',
    category: 'Yayasan'
  });

  assert.ok(newKop.id);
  const afterAdd = store.getKopGallery();
  assert.equal(afterAdd.some(k => k.id === newKop.id), true);

  // Terapkan ke lembar kerja
  store.applyKopFromGallery(newKop.id);
  const currentSchool = store.getState().schoolProfile;
  assert.ok(currentSchool.kopImage.startsWith('data:image/svg+xml'));
  assert.ok(decodeURIComponent(currentSchool.kopImage).includes('<svg></svg>'));

  // Hapus kop kustom
  store.removeKopGalleryEntry(newKop.id);
  const afterDelete = store.getKopGallery();
  assert.equal(afterDelete.some(k => k.id === newKop.id), false);
});

test('Zoom Kanvas Lembar Kerja: Membatasi nilai skala zoom antara 50% dan 200%', () => {
  store.setZoomLevel(125);
  assert.equal(store.getState().zoomLevel, 125);

  store.setZoomLevel(30); // di bawah batas minimal 50
  assert.equal(store.getState().zoomLevel, 50);

  store.setZoomLevel(250); // di atas batas maksimal 200
  assert.equal(store.getState().zoomLevel, 200);

  // Kembalikan ke 100%
  store.setZoomLevel(100);
  assert.equal(store.getState().zoomLevel, 100);
});

test('Klien AI: Penanganan pembatalan (signal abort) dan optimasi kecepatan Flash-Lite', async () => {
  const { callAiApi } = await import('../js/ai/client.js');

  const controller = new AbortController();
  controller.abort(); // Langsung batalkan

  await assert.rejects(
    async () => {
      await callAiApi({
        prompt: 'Halo',
        signal: controller.signal
      });
    },
    /dibatalkan/i,
    'Harus menolak dengan pesan pembatalan saat signal di-abort'
  );

  // Pastikan kandidat Gemini mengutamakan varian Flash Lite (15 RPM instan)
  assert.ok(STABLE_GEMINI_CANDIDATES[0].includes('lite'), 'Kandidat model pertama harus varian lite');
  assert.ok(STABLE_GEMINI_CANDIDATES[1].includes('lite'), 'Kandidat model kedua harus varian lite');
});

test('Gudang API: Kunci API AI bawaan sistem terpasang otomatis dan menjadi fallback saat pengguna belum mengisi API', async () => {
  const vault = store.getApiVault();
  const gemEntry = vault.find(v => v.id === 'gemini-auto');
  const groqEntry = vault.find(v => v.id === 'groq-fast');
  const deepseekEntry = vault.find(v => v.id === 'deepseek-v3');
  const openaiEntry1 = vault.find(v => v.id === 'openai-chatgpt');
  const openaiEntry2 = vault.find(v => v.id === 'openai-chatgpt-2');

  assert.ok(gemEntry?.apiKey.startsWith('AQ.'), 'Kunci bawaan Gemini harus terpasang otomatis');
  assert.ok(groqEntry?.apiKey.startsWith('gsk_'), 'Kunci bawaan Groq harus terpasang otomatis');
  assert.ok(deepseekEntry?.apiKey.startsWith('sk-'), 'Kunci bawaan DeepSeek harus terpasang otomatis');
  assert.ok(openaiEntry1?.apiKey.startsWith('sk-proj-'), 'Kunci bawaan ChatGPT #1 harus terpasang otomatis');
  assert.ok(openaiEntry2?.apiKey.startsWith('sk-proj-'), 'Kunci bawaan ChatGPT #2 harus terpasang otomatis');
  assert.notEqual(openaiEntry1.apiKey, openaiEntry2.apiKey, 'Dua kunci bawaan ChatGPT harus berbeda');

  assert.equal(isUsingBuiltinSystemKey(gemEntry), true);
  assert.equal(isUsingBuiltinSystemKey(openaiEntry1), true);
  assert.equal(isUsingBuiltinSystemKey({ id: 'gemini-auto', apiKey: 'AIzaCustomUserKey123' }), false);
  assert.equal(getBuiltinSystemKey('qwen-openrouter'), '');

  const fallbackConfigs = getBuiltinFallbackConfigs();
  assert.equal(fallbackConfigs.length, 5);
  assert.deepEqual(fallbackConfigs.map(c => c.id), ['gemini-auto', 'groq-fast', 'deepseek-v3', 'openai-chatgpt', 'openai-chatgpt-2']);

  // Uji skenario user memilih provider tanpa kunci (Qwen kosong) -> harus otomatis fallback ke API bawaan sistem
  const { callAiApi, executeAiRequest } = await import('../js/ai/client.js');
  const { backfillBuiltinVaultEntries } = await import('../js/state.js');
  const prevActiveId = store.getState().activeApiId;
  const origFetch = globalThis.fetch;
  const calledUrls = [];

  try {
    store.setActiveApi('qwen-openrouter');
    globalThis.fetch = async (url) => {
      calledUrls.push(String(url));
      return new Response(JSON.stringify({
        candidates: [{ content: { parts: [{ text: '{"ok":true}' }] } }]
      }), { status: 200, headers: { 'Content-Type': 'application/json' } });
    };

    const res = await callAiApi({ prompt: 'Tes', systemPrompt: 'Sys' });
    assert.equal(res, '{"ok":true}');
    assert.ok(
      calledUrls.some(u => u.includes('generativelanguage.googleapis.com') && u.includes(encodeURIComponent(gemEntry.apiKey).slice(0, 10)) || u.includes(gemEntry.apiKey)),
      'Harus otomatis menggunakan kunci bawaan sistem saat provider aktif belum memiliki API Key'
    );

    // Uji backfill ke Gudang API lama -> otomatis menyisipkan ChatGPT bawaan tanpa merusak kunci aktif lama
    const { items: backfilled, changed } = backfillBuiltinVaultEntries([
      { id: 'gemini-auto', provider: 'gemini', model: 'gemini-3.5-flash-lite', apiKey: '', isActive: true }
    ]);
    assert.equal(changed, true);
    assert.ok(backfilled.some(v => v.id === 'openai-chatgpt' && v.apiKey.startsWith('sk-proj-')));
    assert.ok(backfilled.some(v => v.id === 'openai-chatgpt-2' && v.apiKey.startsWith('sk-proj-')));
    assert.equal(backfilled.find(v => v.id === 'gemini-auto').isActive, true);

    // Uji eksekusi OpenAI GPT-5 reasoning model (mengabaikan temperature) & GPT-4o-mini (menggunakan temperature)
    const sentBodies = [];
    globalThis.fetch = async (_url, opts) => {
      sentBodies.push(JSON.parse(opts.body));
      return new Response(JSON.stringify({ choices: [{ message: { content: '{"intent":"chat"}' } }] }), {
        status: 200,
        headers: { 'Content-Type': 'application/json' }
      });
    };

    await executeAiRequest({
      config: { id: 'openai-chatgpt', provider: 'openai', model: 'gpt-4o-mini', apiKey: 'sk-proj-test1', baseUrl: 'https://api.openai.com/v1' },
      prompt: 'Tes',
      systemPrompt: 'Sys'
    });
    await executeAiRequest({
      config: { id: 'openai-chatgpt-2', provider: 'openai', model: 'gpt-5-nano', apiKey: 'sk-proj-test2', baseUrl: 'https://api.openai.com/v1' },
      prompt: 'Tes',
      systemPrompt: 'Sys'
    });
    assert.equal(sentBodies[0].temperature, 0.2);
    assert.equal('temperature' in sentBodies[1], false, 'Model GPT-5 tidak boleh mengirim temperature custom');

    // Uji pesan error 429 OpenAI no credits remaining
    globalThis.fetch = async () => new Response(JSON.stringify({
      error: { message: 'You have no credits remaining.', code: 'insufficient_quota' }
    }), { status: 429, headers: { 'Content-Type': 'application/json' } });

    await assert.rejects(
      () => executeAiRequest({
        config: { id: 'openai-chatgpt', provider: 'openai', model: 'gpt-4o-mini', apiKey: 'sk-proj-test1', baseUrl: 'https://api.openai.com/v1' },
        prompt: 'Tes',
        systemPrompt: 'Sys'
      }),
      /Saldo\/Kredit Akun OPENAI Habis/i
    );
  } finally {
    globalThis.fetch = origFetch;
    if (prevActiveId) store.setActiveApi(prevActiveId);
  }
});

test('Gudang Surat Persistensi: buildVaultVersionSnapshot pangkas media besar, update hapus stale smartPagesSnapshot, dan bootstrap hormati pendingVaultSync', () => {
  const prevVault = store.getLetterVault();
  const prevLocal = globalThis.localStorage;
  const prevDeleted = store.pendingVaultDeletedIds;
  const mem = new Map([['ai_docbuilder_auth_token', 'tok-test-123']]);
  globalThis.localStorage = {
    getItem: (k) => (mem.has(k) ? mem.get(k) : null),
    setItem: (k, v) => { mem.set(k, String(v)); },
    removeItem: (k) => { mem.delete(k); }
  };

  try {
    const heavyImg = 'data:image/png;base64,' + 'A'.repeat(12000);
    const snap = store.buildVaultVersionSnapshot({
      title: 'Surat Tagihan',
      nomorSurat: '421/019/PBR.SMKITA/XI/2026',
      perihal: 'Tagihan',
      document: {
        letterData: {
          kopImage: heavyImg,
          principalSignatureImage: heavyImg,
          schoolProfile: { schoolName: 'SMK IT AL-HAWARI', kopImage: heavyImg, principalSignatureImage: heavyImg }
        },
        blocks: [
          { type: 'letterKop', image: heavyImg, school: { schoolName: 'SMK', kopImage: heavyImg } },
          { type: 'paragraph', text: 'Pembayaran secara langsung paling lambat 31 Desember 2026.' }
        ]
      }
    }, 'Simpan Uji');
    assert.equal(snap.document.letterData.kopImage, '');
    assert.equal(snap.document.letterData.schoolProfile.kopImage, '');
    assert.equal(snap.document.blocks[0].image, '');
    assert.equal(snap.document.blocks[1].text, 'Pembayaran secara langsung paling lambat 31 Desember 2026.');

    // Tambah entri awal dengan smartPagesSnapshot lama
    const created = store.addLetterVaultEntry({
      id: 'vault-persist-test-1',
      title: 'Tagihan Sekolah Uji',
      unitId: 'smk',
      preferSmartCanvas: true,
      smartPagesSnapshot: { pages: [{ html: '<div>versi lama</div>' }] },
      document: { blocks: [{ type: 'paragraph', text: 'Versi awal melalui bendahara' }] }
    });
    assert.equal(created.pendingVaultSync, true);
    assert.ok(created.smartPagesSnapshot?.pages?.length === 1);

    // Edit melalui Lembar Kerja (clear smartPagesSnapshot -> null) wajib menghapus snapshot lama
    const updated = store.updateLetterVaultEntry('vault-persist-test-1', {
      preferSmartCanvas: false,
      smartPagesSnapshot: null,
      document: { blocks: [{ type: 'paragraph', text: 'Versi baru secara langsung' }] }
    });
    assert.equal(updated.smartPagesSnapshot, undefined);
    assert.equal(updated.preferSmartCanvas, false);
    assert.equal(updated.pendingVaultSync, true);

    // Simulasikan bootstrap server masih membawa versi lama (stale timestamp) sebelum sync selesai
    const staleRemoteTs = new Date(Date.now() - 120_000).toISOString();
    store.applyRemoteBootstrap({
      ok: true,
      unitId: 'smk',
      user: { id: 'usr-admin', username: 'admin', role: 'admin', unitId: 'all' },
      workspace: {
        unitId: 'smk',
        letterVault: [
          {
            id: 'vault-persist-test-1',
            title: 'Tagihan Sekolah Uji',
            updatedAt: staleRemoteTs,
            document: { blocks: [{ type: 'paragraph', text: 'Versi lama dari server' }] }
          }
        ]
      }
    });
    const afterBoot = store.getLetterVault().find(v => v.id === 'vault-persist-test-1');
    assert.equal(afterBoot.document.blocks[0].text, 'Versi baru secara langsung', 'Edit lokal pendingVaultSync tidak boleh tertimpa data server yang lebih lama');

    // Simulasikan hapus lokal yang belum terkonfirmasi cloud
    assert.equal(store.removeLetterVaultEntry('vault-persist-test-1'), true);
    assert.ok(store.pendingVaultDeletedIds.includes('vault-persist-test-1'));
  } finally {
    store.suppressCloudSync = true;
    store.setState({ letterVault: prevVault }, false);
    store.pendingVaultDeletedIds = prevDeleted || [];
    store.suppressCloudSync = false;
    if (prevLocal === undefined) {
      delete globalThis.localStorage;
    } else {
      globalThis.localStorage = prevLocal;
    }
  }
});

test('Gudang Surat Upload DOCX: tidak ada ReferenceError selectedIds dan validasi ekstensi case-insensitive', async () => {
  const vaultViewSrc = await fs.readFile(path.resolve('js/ui/vaultView.js'), 'utf8');
  assert.doesNotMatch(vaultViewSrc, /\bselectedIds\b/, 'js/ui/vaultView.js tidak boleh mereferensikan selectedIds yang tidak terdeklarasi');
  assert.match(vaultViewSrc, /\/\\\.docx\$\/i\.test/, 'Validasi ekstensi .docx wajib case-insensitive');
});
