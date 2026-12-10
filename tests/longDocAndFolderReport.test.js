import test from 'node:test';
import assert from 'node:assert/strict';

import {
  extractRequestedPageCount,
  classifyUserPromptIntent
} from '../js/ai/chatEngine.js';
import {
  MAX_LONG_DOC_PAGES,
  normalizeLongDocBlueprint,
  splitBlueprintIntoGenerationBatches,
  generateLongDocumentMultiStage
} from '../js/ai/longDocumentEngine.js';
import {
  isIgnoredSystemFile,
  extractLocalFolderFiles,
  detectVaultFolderMentionInPrompt,
  loadVaultFolderAttachments,
  buildFolderSynthesisContext
} from '../js/ai/folderAnalyzer.js';
import { convertAiBlocksToDocumentBlocks } from '../js/ai/client.js';
import {
  aiJsonToSmartDocModel,
  docModelToSmartPages
} from '../js/ui/smartWordCanvas.js';
import { createZipPackage } from '../js/utils/zip.js';

test('extractRequestedPageCount & classifyUserPromptIntent membedakan surat resmi, dokumen s.d. 100 halaman, dan analisa folder menjadi laporan', () => {
  assert.equal(extractRequestedPageCount('buatkan surat undangan rapat guru'), 0);
  assert.equal(extractRequestedPageCount('susun laporan kegiatan 10 halaman lengkap'), 10);
  assert.equal(extractRequestedPageCount('buatkan panduan 20-35 hal siap cetak'), 35);
  assert.equal(extractRequestedPageCount('dokumen komprehensif sampai 100 halaman'), 100);
  assert.equal(extractRequestedPageCount('buat naskah 250 halaman'), 100, 'Harus dibatasi maksimal 100 halaman');

  const letterIntent = classifyUserPromptIntent('buatkan surat undangan wali murid untuk hari Senin', { hasActiveDoc: false });
  assert.equal(letterIntent.documentProfile, 'official_letter');
  assert.equal(letterIntent.preferredIntent, 'create_letter');
  assert.equal(letterIntent.useMultiStageLongDoc, false);

  const long100Intent = classifyUserPromptIntent('buatkan dokumen laporan evaluasi sekolah 100 halaman lengkap dengan tabel', { hasActiveDoc: false });
  assert.equal(long100Intent.documentProfile, 'long_document');
  assert.equal(long100Intent.requestedPageCount, 100);
  assert.equal(long100Intent.useMultiStageLongDoc, true);

  const folderReportIntent = classifyUserPromptIntent(
    'analisa folder Kesiswaan dan buatkan laporan dokumen hasil audit lengkap',
    { hasActiveDoc: true, hasAttachments: true, attachmentCount: 5, hasFolder: true }
  );
  assert.equal(folderReportIntent.actionKind, 'analyze_and_report');
  assert.equal(folderReportIntent.documentProfile, 'folder_analysis_report');
  assert.equal(folderReportIntent.preferredIntent, 'create_letter');
  assert.equal(folderReportIntent.useMultiStageLongDoc, true);

  const editIntent = classifyUserPromptIntent('edit bagian paragraf pembuka agar lebih ringkas', { hasActiveDoc: true });
  assert.equal(editIntent.documentProfile, 'surgical_edit');
  assert.equal(editIntent.preferredIntent, 'edit_letter');
});

test('Pipeline generateLongDocumentMultiStage menghasilkan dokumen 100 halaman utuh hingga Word Pro pages', async () => {
  const blueprint = normalizeLongDocBlueprint({}, {
    requestedPages: MAX_LONG_DOC_PAGES,
    fallbackTitle: 'LAPORAN EVALUASI AKREDITASI 100 HALAMAN',
    folderManifest: {
      source: 'local_folder',
      folderName: 'Akreditasi_2026',
      extractedCount: 3,
      filesMeta: [
        { name: 'profil.docx', relativePath: 'Akreditasi_2026/profil.docx', kind: 'docx', sizeKb: 18, hasText: true },
        { name: 'nilai.csv', relativePath: 'Akreditasi_2026/nilai.csv', kind: 'spreadsheet', sizeKb: 12, hasText: true },
        { name: 'catatan.txt', relativePath: 'Akreditasi_2026/catatan.txt', kind: 'text', sizeKb: 4, hasText: true }
      ]
    },
    userMessage: 'analisa folder Akreditasi_2026 dan buatkan laporan 100 halaman'
  });

  const plannedContentPages = blueprint.chapters.reduce((s, c) => s + c.targetPages, 0);
  assert.equal(plannedContentPages + 2, 100, 'Alokasi halaman isi + sampul + daftar isi harus pas 100 halaman');

  const batches = splitBlueprintIntoGenerationBatches(blueprint, 4);
  assert.ok(batches.length >= 24 && batches.length <= 30, `Batch terpecah aman (${batches.length} batch)`);

  let callSeq = 0;
  const progressEvents = [];
  const res = await generateLongDocumentMultiStage({
    userMessage: 'analisa folder Akreditasi_2026 dan buatkan laporan 100 halaman',
    targetPages: 100,
    documentProfile: 'folder_analysis_report',
    folderManifest: {
      source: 'local_folder',
      folderName: 'Akreditasi_2026',
      totalFiles: 3,
      extractedCount: 3,
      skippedCount: 0,
      byKind: { docx: 1, spreadsheet: 1, text: 1 },
      treeLines: ['- Akreditasi_2026/profil.docx', '- Akreditasi_2026/nilai.csv', '- Akreditasi_2026/catatan.txt'],
      filesMeta: [
        { name: 'profil.docx', relativePath: 'Akreditasi_2026/profil.docx', kind: 'docx', sizeKb: 18, summaryLabel: 'Teks OK', hasText: true },
        { name: 'nilai.csv', relativePath: 'Akreditasi_2026/nilai.csv', kind: 'spreadsheet', sizeKb: 12, summaryLabel: 'Sheet OK', hasText: true },
        { name: 'catatan.txt', relativePath: 'Akreditasi_2026/catatan.txt', kind: 'text', sizeKb: 4, summaryLabel: 'Teks OK', hasText: true }
      ]
    },
    schoolProfile: { schoolName: 'SMK IT Al-Hawari', unitId: 'smk', principalName: 'Dian Nurhamdani, S.Pd.' },
    onProgress: (p) => progressEvents.push(p),
    aiCaller: async ({ systemPrompt }) => {
      callSeq++;
      if (callSeq === 1 && /Arsitek Dokumen/i.test(systemPrompt)) {
        return JSON.stringify({
          title: 'LAPORAN ANALISIS FOLDER AKREDITASI SEKOLAH',
          targetPages: 100,
          includeCover: true,
          includeToc: true,
          chapters: blueprint.chapters
        });
      }
      const bIdx = callSeq - 2;
      const batch = batches[Math.min(bIdx, batches.length - 1)];
      const blocks = [];
      if (batch?.isFirstPartOfChapter) {
        blocks.push({ type: 'heading', text: batch.chapterHeading, alignment: 'center' });
      }
      for (let p = 0; p < (batch?.pagesInBatch || 1); p++) {
        if (p > 0) blocks.push({ type: 'pageBreak' });
        blocks.push({ type: 'subheading', text: `${batch.chapterNumber}.${batch.partIndex}.${p + 1} Uraian Analitis`, alignment: 'left' });
        blocks.push({ type: 'paragraph', text: 'Analisis mendalam terhadap kelengkapan dokumen dan indikator mutu berbasis data aktual folder.', alignment: 'both' });
      }
      return JSON.stringify({
        batchSummary: `Bagian ${batch?.chapterNumber}.${batch?.partIndex} selesai disusun.`,
        blocks
      });
    }
  });

  assert.equal(res.intent, 'create_letter');
  assert.equal(res.letterDraft.documentKind, 'long_document');
  assert.ok(progressEvents.some((p) => p.phase === 'done' && p.percent === 100));

  const docModel = aiJsonToSmartDocModel(res.letterDraft, { schoolName: 'SMK IT Al-Hawari', unitId: 'smk' });
  const converted = docModelToSmartPages(docModel, { schoolName: 'SMK IT Al-Hawari' });
  assert.ok(converted.pages.length >= 95, `Jumlah halaman terakit di Word Pro harus ~100 halaman (aktual: ${converted.pages.length})`);
  assert.ok(converted.pages[1].html.includes('DAFTAR ISI'), 'Halaman 2 harus memuat Daftar Isi otomatis');
  const lastPageHtml = converted.pages[converted.pages.length - 1].html;
  assert.ok(lastPageHtml.includes('INVENTARIS BERKAS FOLDER'), 'Halaman terakhir harus memuat lampiran inventaris berkas folder');
});

test('folderAnalyzer mengekstrak folder lokal, mendeteksi & memuat folder Gudang Dokumen, dan menyusun konteks adil', async () => {
  assert.equal(isIgnoredSystemFile('FolderA/.DS_Store'), true);
  assert.equal(isIgnoredSystemFile('FolderA/~$draft.docx'), true);
  assert.equal(isIgnoredSystemFile('FolderA/node_modules/pkg/a.js'), true);
  assert.equal(isIgnoredSystemFile('FolderA/Laporan_Keuangan.xlsx'), false);

  const docxXml = '<w:document><w:body><w:p><w:r><w:t>Dokumen Rencana Kerja 2026</w:t></w:r></w:p></w:body></w:document>';
  const docxBytes = await createZipPackage({ 'word/document.xml': docxXml }, 'uint8array');

  const localRes = await extractLocalFolderFiles([
    { name: '.DS_Store', webkitRelativePath: 'Kesiswaan/.DS_Store', size: 120 },
    {
      name: 'catatan.txt',
      webkitRelativePath: 'Kesiswaan/catatan.txt',
      type: 'text/plain',
      size: 64,
      text: async () => 'Evaluasi kegiatan ekstrakurikuler semester ganjil berjalan 92%.'
    },
    {
      name: 'raker.docx',
      webkitRelativePath: 'Kesiswaan/raker.docx',
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      size: docxBytes.byteLength,
      arrayBuffer: async () => docxBytes.buffer.slice(docxBytes.byteOffset, docxBytes.byteOffset + docxBytes.byteLength)
    }
  ]);

  assert.equal(localRes.folderManifest.folderName, 'Kesiswaan');
  assert.equal(localRes.folderManifest.extractedCount, 2, 'File sampah .DS_Store harus tersaring');
  assert.equal(localRes.attachments[0].relativePath, 'Kesiswaan/catatan.txt');
  assert.match(localRes.attachments[1].extractedText, /Dokumen Rencana Kerja 2026/);

  const sampleVaultDocs = [
    { id: 'gd-1', title: 'Data OSIS 2026', fileName: 'osis.csv', folder: 'Kesiswaan', category: 'Kesiswaan', sizeBytes: 512, mimeType: 'text/csv' },
    { id: 'gd-2', title: 'Panduan MPLS', fileName: 'mpls.pdf', folder: 'Kesiswaan', category: 'Kesiswaan', sizeBytes: 20480, mimeType: 'application/pdf', notes: 'Jadwal pengenalan lingkungan sekolah' },
    { id: 'gd-3', title: 'Instrumen Akreditasi', fileName: 'borang.docx', folder: 'Akreditasi & Mutu', category: 'Akreditasi', sizeBytes: 10240 }
  ];

  assert.equal(detectVaultFolderMentionInPrompt('tolong analisa folder Kesiswaan dan buatkan laporan', sampleVaultDocs), 'Kesiswaan');
  assert.equal(detectVaultFolderMentionInPrompt('analisa semua file di gudang dokumen sekarang', sampleVaultDocs), '__ALL__');
  assert.equal(detectVaultFolderMentionInPrompt('buatkan surat undangan rapat guru', sampleVaultDocs), null);

  const csvBase64 = Buffer.from('Nama,Jabatan\nRina,Ketua OSIS', 'utf8').toString('base64');
  const mockStore = {
    getGeneralDocuments: () => sampleVaultDocs,
    getGeneralDocFileLocal: async (id) => (id === 'gd-1' ? { id, fileBase64: csvBase64, mimeType: 'text/csv' } : null)
  };

  const vaultRes = await loadVaultFolderAttachments('Kesiswaan', { storeRef: mockStore });
  assert.equal(vaultRes.folderManifest.source, 'vault_folder');
  assert.equal(vaultRes.attachments.length, 2);
  assert.match(vaultRes.attachments[0].extractedText, /Rina \| Ketua OSIS/);
  assert.equal(vaultRes.attachments[1].extractionMethod, 'vault_metadata_only');
  assert.match(vaultRes.attachments[1].extractedText, /Panduan MPLS/);

  const synthCtx = buildFolderSynthesisContext(vaultRes.attachments, vaultRes.folderManifest, {
    maxTotalChars: 12000,
    focusFileNames: ['osis.csv']
  });
  assert.match(synthCtx, /MANIFEST FOLDER \(Gudang Dokumen\): "Kesiswaan"/);
  assert.match(synthCtx, /Kesiswaan\/osis\.csv/);
  assert.match(synthCtx, /Kesiswaan\/mpls\.pdf/);
});

test('convertAiBlocksToDocumentBlocks mendukung heading, subheading, identity, table, dan pageBreak tanpa menjatuhkan blok', () => {
  const blocks = convertAiBlocksToDocumentBlocks([
    { type: 'heading', text: 'BAB I PENDAHULUAN', alignment: 'center' },
    { type: 'subheading', text: '1.1 Latar Belakang', alignment: 'left' },
    { type: 'paragraph', text: 'Paragraf utama dokumen.', alignment: 'both' },
    { type: 'identity', rows: [{ label: 'Nama', value: 'SMK IT Al-Hawari' }] },
    { type: 'pageBreak' },
    { type: 'table', rows: [['No', 'Uraian'], ['1', 'Selesai']] }
  ]);

  assert.equal(blocks.length, 6);
  assert.equal(blocks[0].runs[0].fontSizeHalfPt, 28);
  assert.equal(blocks[1].runs[0].fontSizeHalfPt, 26);
  assert.equal(blocks[3].type, 'identityTable');
  assert.equal(blocks[3].rows[0].value, ': SMK IT Al-Hawari');
  assert.equal(blocks[4].type, 'pageBreak');
  assert.equal(blocks[5].type, 'table');
});
