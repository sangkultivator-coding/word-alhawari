import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';

import {
  classifyUserPromptIntent,
  isDirectExecutionCommand,
  normalizeAiChatResponse,
  buildChatCopilotUserPrompt
} from '../js/ai/chatEngine.js';
import {
  applySurgicalPatchesToSmartPages,
  applySurgicalPatchesToDocModel
} from '../js/ai/surgicalEdit.js';
import {
  aiJsonToSmartDocModel,
  docModelToSmartPages
} from '../js/ui/smartWordCanvas.js';
import {
  extractDocxXmlText,
  extractPptxSlideText,
  extractDocumentForAiAnalysis,
  formatAttachmentsExtractionContext
} from '../js/ai/documentOcr.js';
import { createZipPackage } from '../js/utils/zip.js';

test('Word Pro Copilot tidak menimpa tab aktif (#main-content-view) atau membuka tab AI Asisten', async () => {
  const srcPath = path.resolve('js/ui/aiChatWorkspace.js');
  const source = await fs.readFile(srcPath, 'utf8');

  assert.match(source, /aichat-mount-root/, 'renderAiChatWorkspace harus me-mount di wrapper anak agar bersih saat pindah tab');
  assert.match(source, /ctrl\.mode\s*===\s*'full'\s*&&\s*activeTab\s*&&\s*activeTab\s*!==\s*'ai-chat'/, 'refreshConnectedChatControllers wajib mengabaikan controller full saat tab aktif bukan ai-chat');
  assert.match(source, /existing\.mode\s*===\s*'full'/, 'initChatController wajib membersihkan controller mode full sebelumnya');
  assert.match(source, /if\s*\(\s*!isFull\s*\)\s*return;[\s\S]*onOpenEditorTab/, 'Mode drawer tidak boleh memicu perpindahan tab editor/AI Asisten');
});

test('classifyUserPromptIntent & normalizeAiChatResponse mematuhi edit, buat ulang, hapus, analisa OCR, dan dokumen panjang', () => {
  const editIntent = classifyUserPromptIntent('edit paragraf 2 agar kalimatnya lebih baku', { hasActiveDoc: true });
  assert.equal(editIntent.actionKind, 'edit');
  assert.equal(editIntent.preferredIntent, 'edit_letter');

  const recreateIntent = classifyUserPromptIntent('buat ulang dokumen ini dari awal', { hasActiveDoc: true });
  assert.equal(recreateIntent.actionKind, 'recreate');
  assert.equal(recreateIntent.preferredIntent, 'create_letter');

  const deleteIntent = classifyUserPromptIntent('hapus halaman 2 dan kosongkan bagian tabel bawah', { hasActiveDoc: true });
  assert.equal(deleteIntent.actionKind, 'delete');
  assert.equal(deleteIntent.preferredIntent, 'edit_letter');
  assert.equal(isDirectExecutionCommand('kosongkan dokumen'), true);

  const analyzeIntent = classifyUserPromptIntent('analisa dan pindai ocr isi berkas lampiran ini', { hasActiveDoc: true, hasAttachments: true });
  assert.equal(analyzeIntent.actionKind, 'analyze');
  assert.equal(analyzeIntent.preferredIntent, 'chat');

  const longIntent = classifyUserPromptIntent('buatkan proposal kegiatan pesantren kilat 4 halaman lengkap dengan BAB I-III dan RAB', { hasActiveDoc: false });
  assert.equal(longIntent.isLongDocument, true);
  assert.equal(longIntent.preferredIntent, 'create_letter');

  // Normalisasi: buat ulang yang keliru dilabeli edit_letter dengan blocks penuh -> create_letter
  const normRecreate = normalizeAiChatResponse(
    {
      intent: 'edit_letter',
      editPlan: {
        letterTitle: 'SURAT UNDANGAN BARU',
        blocks: [{ type: 'paragraph', text: 'Dengan hormat...' }]
      }
    },
    { userMessage: 'buat ulang surat undangan ini', hasActiveDoc: true, executionMode: 'direct_apply' }
  );
  assert.equal(normRecreate.intent, 'create_letter');
  assert.ok(normRecreate.letterDraft);

  // Normalisasi: analisa murni tetap menjadi chat agar tidak menimpa kanvas aktif
  const normAnalyze = normalizeAiChatResponse(
    {
      intent: 'edit_letter',
      reply: 'Ringkasan analisa isi dokumen lengkap.',
      editPlan: { patches: [] }
    },
    { userMessage: 'tolong analisa isi dokumen ini', hasActiveDoc: true, executionMode: 'direct_apply' }
  );
  assert.equal(normAnalyze.intent, 'chat');

  // Prompt menyertakan instruksi klasifikasi dan konteks ekstraksi lampiran
  const builtPrompt = buildChatCopilotUserPrompt({
    userMessage: 'buatkan proposal SOP kerja 3 halaman',
    extractedAttachmentsContext: '=== LAMPIRAN 1 ===\nData SOP awal'
  });
  assert.match(builtPrompt, /DOKUMEN PANJANG MULTI-HALAMAN/);
  assert.match(builtPrompt, /KONTEN EKSTRAKSI & OCR LAMPIRAN PENGGUNA/);
});

test('Surgical Delete (deleteBlock tabel, deletePage, clearDocument) berjalan pada Word Pro & DocumentModel', () => {
  const smartPages = [
    {
      id: 'sp-1',
      html: '<p>Paragraf pembuka</p><table border="1"><tbody><tr><td>Sel A1</td><td>Sel B1</td></tr></tbody></table><p>Paragraf akhir</p>',
      isManualBreak: false
    },
    {
      id: 'sp-2',
      html: '<p>Halaman kedua isi lampiran</p>',
      isManualBreak: true
    }
  ];

  // Hapus tabel saat allowTableDelete: true
  const delTableRes = applySurgicalPatchesToSmartPages(
    smartPages,
    { patches: [{ op: 'deleteBlock', blockId: 'p0_t0' }] },
    { allowTableDelete: true }
  );
  assert.equal(delTableRes.appliedCount, 1);
  assert.ok(!delTableRes.pages[0].html.includes('<table'), 'Tabel p0_t0 harus terhapus');

  // Hapus halaman 2
  const delPageRes = applySurgicalPatchesToSmartPages(
    smartPages,
    { patches: [{ op: 'deletePage', pageIndex: 1 }] }
  );
  assert.equal(delPageRes.appliedCount, 1);
  assert.equal(delPageRes.pages.length, 1);

  // Kosongkan dokumen
  const clearRes = applySurgicalPatchesToSmartPages(
    smartPages,
    { patches: [{ op: 'clearDocument' }] }
  );
  assert.equal(clearRes.appliedCount, 1);
  assert.equal(clearRes.pages.length, 1);
  assert.equal(clearRes.pages[0].html, '<p><br></p>');

  // Uji pada DocumentModel langsung (Lembar Kerja)
  const docModel = {
    blocks: [
      { type: 'paragraph', style: 'letterBody', text: 'Halaman 1', runs: [{ text: 'Halaman 1' }] },
      { type: 'pageBreak' },
      { type: 'paragraph', style: 'letterBody', text: 'Halaman 2', runs: [{ text: 'Halaman 2' }] }
    ]
  };
  const modelDelPage = applySurgicalPatchesToDocModel(docModel, {
    patches: [{ op: 'deletePage', pageIndex: 1 }]
  });
  assert.equal(modelDelPage.appliedCount, 1);
  assert.equal(modelDelPage.docModel.blocks.length, 1);
  assert.equal(modelDelPage.docModel.blocks[0].text, 'Halaman 1');

  const modelClear = applySurgicalPatchesToDocModel(docModel, {
    patches: [{ op: 'clearDocument' }]
  });
  assert.equal(modelClear.appliedCount, 1);
  assert.equal(modelClear.docModel.blocks.length, 1);
  assert.equal(modelClear.docModel.blocks[0].text, '');
});

test('aiJsonToSmartDocModel & docModelToSmartPages mendukung long_document tanpa kop/nomor paksa dan multi pageBreak', () => {
  const longPayload = {
    documentKind: 'long_document',
    hideKop: true,
    hideNomor: true,
    letterTitle: 'PROPOSAL KEGIATAN LITERASI SEKOLAH',
    blocks: [
      { type: 'heading', text: 'BAB I PENDAHULUAN', alignment: 'center' },
      { type: 'paragraph', text: 'Latar belakang program literasi sekolah terpadu.', alignment: 'both' },
      { type: 'pageBreak' },
      { type: 'heading', text: 'BAB II RENCANA ANGGARAN BIAYA', alignment: 'center' },
      {
        type: 'table',
        rows: [
          ['No', 'Komponen', 'Anggaran'],
          ['1', 'Pengadaan Buku', 'Rp2.500.000']
        ]
      }
    ]
  };

  const docModel = aiJsonToSmartDocModel(longPayload, { schoolName: 'SMK IT Al-Hawari', unitId: 'smk' });
  assert.equal(docModel.documentKind, 'long_document');
  assert.equal(docModel.pageSetup.showKop, false);
  assert.equal(docModel.blocks.some((b) => b.type === 'letterKop'), false);

  const converted = docModelToSmartPages(docModel, { schoolName: 'SMK IT Al-Hawari' });
  assert.equal(converted.pages.length, 2, 'Harus menghasilkan 2 halaman sesuai pageBreak');
  assert.ok(!converted.pages[0].html.includes('Nomor: -'), 'Tidak boleh memaksa baris Nomor: - saat hideNomor aktif');
  assert.ok(converted.pages[1].html.includes('BAB II RENCANA ANGGARAN BIAYA'));
  assert.ok(converted.pages[1].html.includes('<table'));
});

test('documentOcr.js mengekstrak DOCX XML, PPTX XML, CSV, TXT, dan memformat konteks OCR', async () => {
  const sampleDocxXml = `
    <w:document><w:body>
      <w:p><w:r><w:t>LAPORAN HASIL SUPERVISI</w:t></w:r></w:p>
      <w:tbl>
        <w:tr><w:tc><w:p><w:r><w:t>No</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Kegiatan</w:t></w:r></w:p></w:tc></w:tr>
        <w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Audit Lab Komputer</w:t></w:r></w:p></w:tc></w:tr>
      </w:tbl>
    </w:body></w:document>
  `;
  const docxText = extractDocxXmlText(sampleDocxXml);
  assert.match(docxText, /LAPORAN HASIL SUPERVISI/);
  assert.match(docxText, /\| 1 \| Audit Lab Komputer \|/);

  const samplePptxXml = '<p:sld><a:p><a:r><a:t>Slide Presentasi Raker 2026</a:t></a:r></a:p></p:sld>';
  assert.equal(extractPptxSlideText(samplePptxXml), 'Slide Presentasi Raker 2026');

  const docxBytes = await createZipPackage({ 'word/document.xml': sampleDocxXml }, 'uint8array');
  const docxExtracted = await extractDocumentForAiAnalysis({
    name: 'laporan.docx',
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    arrayBuffer: async () => docxBytes.buffer.slice(docxBytes.byteOffset, docxBytes.byteOffset + docxBytes.byteLength)
  });
  assert.equal(docxExtracted.extractionMethod, 'docx_xml');
  assert.match(docxExtracted.extractedText, /Audit Lab Komputer/);

  const pptxBytes = await createZipPackage({ 'ppt/slides/slide1.xml': samplePptxXml }, 'uint8array');
  const pptxExtracted = await extractDocumentForAiAnalysis({
    name: 'raker.pptx',
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    arrayBuffer: async () => pptxBytes.buffer.slice(pptxBytes.byteOffset, pptxBytes.byteOffset + pptxBytes.byteLength)
  });
  assert.equal(pptxExtracted.extractionMethod, 'pptx_xml');
  assert.match(pptxExtracted.extractedText, /Slide Presentasi Raker 2026/);

  const csvExtracted = await extractDocumentForAiAnalysis({
    name: 'rekap.csv',
    type: 'text/csv',
    size: 40,
    text: async () => 'Nama,Kelas\nAhmad Fauzi,XII DKV 1'
  });
  assert.equal(csvExtracted.extractionMethod, 'spreadsheet_table');
  assert.match(csvExtracted.extractedText, /Ahmad Fauzi/);

  const formattedCtx = formatAttachmentsExtractionContext([docxExtracted, pptxExtracted]);
  assert.match(formattedCtx, /LAMPIRAN 1: laporan\.docx/);
  assert.match(formattedCtx, /LAMPIRAN 2: raker\.pptx/);
});
