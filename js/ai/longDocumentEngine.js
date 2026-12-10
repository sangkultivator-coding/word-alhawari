/**
 * longDocumentEngine.js - Mesin Generasi Dokumen Panjang Multi-Tahap (6 s.d. 100 Halaman)
 * Mengatasi batas output token tunggal LLM dengan arsitektur:
 *   1. Master Blueprint (struktur bab, halaman per bab, pemetaan berkas sumber)
 *   2. Penulisan Berurutan per Batch (maks. 4 halaman per batch + rollingSummary konsistensi)
 *   3. Perakitan Akhir Otomatis (Sampul, Daftar Isi berhalaman, Konten Bab, & Lampiran Inventaris)
 */

import { buildFolderSynthesisContext } from './folderAnalyzer.js';

export const MAX_LONG_DOC_PAGES = 100;
export const DEFAULT_PAGES_PER_BATCH = 4;

function extractJsonStringFromRaw(raw) {
  if (raw && typeof raw === 'object') return raw;
  let str = String(raw || '').trim();
  if (!str) throw new Error('Respons AI kosong.');
  const fenceMatch = str.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
  if (fenceMatch) str = fenceMatch[1].trim();
  try {
    return JSON.parse(str);
  } catch (_) {
    const firstBrace = str.indexOf('{');
    const lastBrace = str.lastIndexOf('}');
    if (firstBrace !== -1 && lastBrace > firstBrace) {
      return JSON.parse(str.slice(firstBrace, lastBrace + 1));
    }
    throw new Error('Output AI tidak berisi objek JSON yang valid.');
  }
}

function buildDefaultChapters({ requestedPages = 15, folderManifest = null, userMessage = '' } = {}) {
  const lower = String(userMessage || '').toLowerCase();
  const isFolderReport = Boolean(folderManifest) || /\b(analisa|analisis|folder|audit|evaluasi|laporan)\b/i.test(lower);
  const isProposal = /\b(proposal|pengajuan|rab\b|kegiatan)\b/i.test(lower);
  const isSopOrGuide = /\b(sop\b|panduan|pedoman|modul|buku|tata\s+tertib)\b/i.test(lower);

  const fileNames = (folderManifest?.filesMeta || []).map((f) => f.name || f.relativePath).filter(Boolean);
  let templates;

  if (isFolderReport) {
    templates = [
      { title: 'BAB I PENDAHULUAN & KONTEKS ANALISIS', weight: 0.14, includeTable: false, sections: ['1.1 Latar Belakang', '1.2 Ruang Lingkup & Tujuan', '1.3 Metodologi Analisis Dokumen'] },
      { title: 'BAB II PROFIL & INVENTARISASI BERKAS FOLDER', weight: 0.18, includeTable: true, tableTopic: 'Rekapitulasi Profil Seluruh Berkas', sections: ['2.1 Struktur Direktori & Klasifikasi Format', '2.2 Kelengkapan Administratif Berkas'] },
      { title: 'BAB III ANALISIS MENDALAM ISI DOKUMEN', weight: 0.34, includeTable: true, tableTopic: 'Matriks Temuan, Angka Kunci, & Substansi per Berkas', sections: ['3.1 Bedah Substansi per Dokumen', '3.2 Sinkronisasi Data, Tanggal, & Angka'] },
      { title: 'BAB IV IDENTIFIKASI MASALAH, RISIKO, & PELUANG', weight: 0.18, includeTable: true, tableTopic: 'Daftar Temuan Risiko & Status Tindak Lanjut', sections: ['4.1 Ketidaksesuaian / Kesenjangan Administrasi', '4.2 Analisis Dampak & Prioritas'] },
      { title: 'BAB V KESIMPULAN & REKOMENDASI TINDAK LANJUT', weight: 0.16, includeTable: true, tableTopic: 'Peta Jalan Rencana Aksi & Penanggung Jawab', sections: ['5.1 Kesimpulan Umum', '5.2 Rekomendasi Operasional', '5.3 Penutup'] }
    ];
  } else if (isProposal) {
    templates = [
      { title: 'BAB I PENDAHULUAN', weight: 0.18, includeTable: false, sections: ['1.1 Latar Belakang', '1.2 Dasar Pelaksanaan', '1.3 Tujuan & Sasaran'] },
      { title: 'BAB II KONSEP & DESKRIPSI PROGRAM', weight: 0.24, includeTable: false, sections: ['2.1 Nama & Tema Kegiatan', '2.2 Bentuk & Materi Kegiatan', '2.3 Peserta & Pemangku Kepentingan'] },
      { title: 'BAB III ORGANISASI & JADWAL PELAKSANAAN', weight: 0.24, includeTable: true, tableTopic: 'Susunan Panitia & Jadwal Detail Kegiatan', sections: ['3.1 Susunan Kepanitiaan', '3.2 Matriks Jadwal & Rundown'] },
      { title: 'BAB IV RENCANA ANGGARAN BIAYA (RAB)', weight: 0.20, includeTable: true, tableTopic: 'Rincian Anggaran Pendapatan dan Belanja Kegiatan', sections: ['4.1 Sumber Dana', '4.2 Rincian Biaya Operasional'] },
      { title: 'BAB V EVALUASI & PENUTUP', weight: 0.14, includeTable: false, sections: ['5.1 Indikator Keberhasilan', '5.2 Lembar Pengesahan & Penutup'] }
    ];
  } else if (isSopOrGuide) {
    templates = [
      { title: 'BAB I KETENTUAN UMUM & TUJUAN', weight: 0.18, includeTable: false, sections: ['1.1 Tujuan Dokumen', '1.2 Ruang Lingkup Penerapan', '1.3 Definisi & Istilah'] },
      { title: 'BAB II TUGAS, WEWENANG, & STANDAR MUTU', weight: 0.22, includeTable: true, tableTopic: 'Matriks Peran & Tanggung Jawab (RACI)', sections: ['2.1 Struktur Tanggung Jawab', '2.2 Standar Kualitas & SLA'] },
      { title: 'BAB III PROSEDUR OPERASIONAL RINCI', weight: 0.36, includeTable: true, tableTopic: 'Alur Langkah Kerja, Input, Output, & Waktu', sections: ['3.1 Alur Utama Prosedur', '3.2 Penanganan Pengecualian & Eskalasi'] },
      { title: 'BAB IV PENGAWASAN, FORMULIR, & PENUTUP', weight: 0.24, includeTable: true, tableTopic: 'Daftar Formulir & Checklist Kepatuhan', sections: ['4.1 Audit Internal & Evaluasi Berkala', '4.2 Lampiran Instrumen'] }
    ];
  } else {
    templates = [
      { title: 'BAB I PENDAHULUAN', weight: 0.18, includeTable: false, sections: ['1.1 Latar Belakang', '1.2 Maksud & Tujuan', '1.3 Ruang Lingkup'] },
      { title: 'BAB II URAIAN MATERI & DATA POKOK', weight: 0.30, includeTable: true, tableTopic: 'Ikhtisar Data & Klasifikasi Materi', sections: ['2.1 Gambaran Umum', '2.2 Rincian Data & Penjelasan'] },
      { title: 'BAB III PEMBAHASAN & ANALISIS MENDALAM', weight: 0.34, includeTable: true, tableTopic: 'Matriks Evaluasi & Capaian', sections: ['3.1 Pembahasan Terperinci', '3.2 Identifikasi Kendala & Solusi'] },
      { title: 'BAB IV KESIMPULAN & PENUTUP', weight: 0.18, includeTable: false, sections: ['4.1 Kesimpulan', '4.2 Saran & Penutup'] }
    ];
  }

  return templates.map((t, idx) => ({
    title: t.title,
    targetPages: Math.max(1, Math.round(requestedPages * t.weight)),
    sections: t.sections,
    includeTable: t.includeTable,
    tableTopic: t.tableTopic || '',
    sourceFileNames: fileNames.length > 0 && idx >= 1 && idx <= 3 ? fileNames : []
  }));
}

/**
 * Menormalkan rancangan Master Blueprint dokumen panjang agar target halaman tepat (maks 100 hal.) dan tiap bab lengkap.
 */
export function normalizeLongDocBlueprint(rawBlueprint = {}, {
  requestedPages = 15,
  fallbackTitle = 'LAPORAN DOKUMEN LENGKAP',
  folderManifest = null,
  userMessage = ''
} = {}) {
  const safeRequested = Math.min(MAX_LONG_DOC_PAGES, Math.max(4, Number(requestedPages) || 15));
  const raw = (rawBlueprint && typeof rawBlueprint === 'object') ? rawBlueprint : {};
  const targetPages = Math.min(
    MAX_LONG_DOC_PAGES,
    Math.max(4, Number(raw.targetPages) || safeRequested)
  );

  const includeCover = raw.includeCover !== undefined ? Boolean(raw.includeCover) : targetPages >= 6;
  const includeToc = raw.includeToc !== undefined ? Boolean(raw.includeToc) : targetPages >= 6;
  const frontMatterPages = (includeCover ? 1 : 0) + (includeToc ? 1 : 0);
  const contentPageBudget = Math.max(2, targetPages - frontMatterPages);

  let chaptersRaw = Array.isArray(raw.chapters) && raw.chapters.length > 0
    ? raw.chapters.filter((c) => c && (c.title || c.heading))
    : buildDefaultChapters({ requestedPages: contentPageBudget, folderManifest, userMessage });

  // Untuk dokumen ekstra panjang (> 24 hal.) dengan terlalu sedikit bab default, pecah bab agar struktur kaya & masuk akal
  let normalizedChapters = chaptersRaw.map((c, idx) => ({
    chapterNumber: idx + 1,
    title: String(c.title || c.heading || `BAB ${idx + 1}`).trim(),
    targetPages: Math.max(1, Number(c.targetPages) || Math.ceil(contentPageBudget / chaptersRaw.length)),
    sections: Array.isArray(c.sections) ? c.sections.map((s) => String(s || '').trim()).filter(Boolean) : [],
    includeTable: Boolean(c.includeTable),
    tableTopic: String(c.tableTopic || '').trim(),
    sourceFileNames: Array.isArray(c.sourceFileNames) ? c.sourceFileNames.map((n) => String(n || '').trim()).filter(Boolean) : []
  }));

  // Skalakan total targetPages seluruh bab agar sama persis dengan contentPageBudget
  const rawSum = normalizedChapters.reduce((acc, c) => acc + c.targetPages, 0) || normalizedChapters.length;
  let assignedSum = 0;
  normalizedChapters = normalizedChapters.map((c, idx) => {
    if (idx === normalizedChapters.length - 1) {
      const rem = Math.max(1, contentPageBudget - assignedSum);
      return { ...c, targetPages: rem };
    }
    const scaled = Math.max(1, Math.round((c.targetPages / rawSum) * contentPageBudget));
    const clamped = Math.min(scaled, Math.max(1, contentPageBudget - assignedSum - (normalizedChapters.length - 1 - idx)));
    assignedSum += clamped;
    return { ...c, targetPages: clamped };
  });

  const lowerMsg = String(userMessage || '').toLowerCase();
  const asksKop = /\b(pakai\s+kop|dengan\s+kop|surat\s+resmi|surat\s+keputusan|\bsk\b|proposal\s+sekolah)\b/i.test(lowerMsg);
  const hidesKopExplicit = /\b(tanpa\s+kop|non[- ]?kop|bukan\s+surat)\b/i.test(lowerMsg);

  return {
    title: String(raw.title || raw.letterTitle || fallbackTitle).trim().toUpperCase(),
    subtitle: String(raw.subtitle || (folderManifest ? `Laporan Analisis Komprehensif Folder "${folderManifest.folderName}"` : 'Dokumen Administrasi & Analisis Resmi')).trim(),
    documentType: String(raw.documentType || (folderManifest ? 'LAPORAN ANALISIS DOKUMEN' : 'DOKUMEN LENGKAP')).trim(),
    targetPages,
    includeCover,
    includeToc,
    hideKop: hidesKopExplicit ? true : (raw.hideKop !== undefined ? Boolean(raw.hideKop) : !asksKop),
    hideNomor: raw.hideNomor !== undefined ? Boolean(raw.hideNomor) : !asksKop,
    hideMetaRecipient: raw.hideMetaRecipient !== undefined ? Boolean(raw.hideMetaRecipient) : true,
    hideSignature: raw.hideSignature !== undefined ? Boolean(raw.hideSignature) : false,
    paperSize: String(raw.paperSize || 'a4').toLowerCase(),
    orientation: String(raw.orientation || 'portrait').toLowerCase(),
    fontFamily: String(raw.fontFamily || 'Times New Roman'),
    fontSize: String(raw.fontSize || '12'),
    lineSpacing: String(raw.lineSpacing || '1.5'),
    chapters: normalizedChapters
  };
}

/**
 * Memecah bab-bab dalam blueprint ke batch penulisan terukur (maks `maxPagesPerBatch` halaman per panggilan AI).
 */
export function splitBlueprintIntoGenerationBatches(blueprint = {}, maxPagesPerBatch = DEFAULT_PAGES_PER_BATCH) {
  const safeMax = Math.max(1, Math.min(6, Number(maxPagesPerBatch) || DEFAULT_PAGES_PER_BATCH));
  const chapters = Array.isArray(blueprint?.chapters) ? blueprint.chapters : [];
  const batches = [];
  let cursorPage = (blueprint?.includeCover ? 1 : 0) + (blueprint?.includeToc ? 1 : 0) + 1;

  for (const ch of chapters) {
    const chPages = Math.max(1, Number(ch.targetPages) || 1);
    const totalParts = Math.ceil(chPages / safeMax);
    const sections = Array.isArray(ch.sections) ? ch.sections : [];

    for (let part = 0; part < totalParts; part++) {
      const remainingInCh = chPages - part * safeMax;
      const pagesInBatch = Math.min(safeMax, remainingInCh);
      const pageStart = cursorPage;
      const pageEnd = cursorPage + pagesInBatch - 1;
      cursorPage += pagesInBatch;

      const secSlice = sections.length > 0
        ? sections.slice(
            Math.floor((part * sections.length) / totalParts),
            Math.max(
              Math.floor((part * sections.length) / totalParts) + 1,
              Math.ceil(((part + 1) * sections.length) / totalParts)
            )
          )
        : [];

      batches.push({
        batchIndex: batches.length,
        totalBatches: 0, // diisi setelah loop selesai
        chapterNumber: ch.chapterNumber,
        chapterHeading: ch.title,
        partIndex: part + 1,
        totalParts,
        isFirstPartOfChapter: part === 0,
        isLastPartOfChapter: part === totalParts - 1,
        pageStart,
        pageEnd,
        pagesInBatch,
        sections: secSlice,
        includeTable: Boolean(ch.includeTable) && (part === 0 || totalParts > 1),
        tableTopic: ch.tableTopic || '',
        sourceFileNames: ch.sourceFileNames || []
      });
    }
  }

  return batches.map((b) => ({ ...b, totalBatches: batches.length }));
}

function normalizeBatchBlocks(rawBlocks = [], pagesInBatch = 1) {
  const cleaned = (Array.isArray(rawBlocks) ? rawBlocks : []).filter((b) => b && typeof b === 'object' && b.type);
  if (pagesInBatch <= 1 || cleaned.length < 3) return cleaned;

  const existingBreaks = cleaned.filter((b) => String(b.type).toLowerCase() === 'pagebreak').length;
  const neededBreaks = Math.max(0, pagesInBatch - 1 - existingBreaks);
  if (neededBreaks === 0) return cleaned;

  // Sisipkan pageBreak di batas subheading/heading atau interval paragraf merata agar skala halaman tetap tercapai
  const out = [];
  const step = Math.max(2, Math.floor(cleaned.length / (neededBreaks + 1)));
  let inserted = 0;

  for (let i = 0; i < cleaned.length; i++) {
    const cur = cleaned[i];
    const prev = out[out.length - 1];
    const isBreakAlready = String(cur.type).toLowerCase() === 'pagebreak' || String(prev?.type || '').toLowerCase() === 'pagebreak';
    if (
      inserted < neededBreaks
      && i > 0
      && i < cleaned.length - 1
      && !isBreakAlready
      && (cur.type === 'subheading' || cur.type === 'heading' || i % step === 0)
    ) {
      out.push({ type: 'pageBreak' });
      inserted++;
    }
    out.push(cur);
  }
  return out;
}

/**
 * Merakit sampul, daftar isi otomatis, blok semua batch bab, dan lampiran inventaris folder menjadi satu `letterDraft` utuh.
 */
export function assembleLongDocumentDraft(blueprint = {}, batchResults = [], {
  schoolProfile = null,
  folderManifest = null
} = {}) {
  const safeBp = normalizeLongDocBlueprint(blueprint, {
    requestedPages: blueprint?.targetPages || 15,
    folderManifest
  });
  const bodyBlocks = [];
  const tocEntries = [];
  let runningPage = (safeBp.includeCover ? 1 : 0) + (safeBp.includeToc ? 1 : 0) + 1;

  for (let i = 0; i < batchResults.length; i++) {
    const br = batchResults[i] || {};
    const blocks = Array.isArray(br.blocks) ? br.blocks : [];

    // Pastikan setiap batch dimulai di halaman barunya sesuai pemetaan pageStart-pageEnd
    if (i > 0 && bodyBlocks.length > 0) {
      const last = bodyBlocks[bodyBlocks.length - 1];
      if (String(last?.type || '').toLowerCase() !== 'pagebreak') {
        bodyBlocks.push({ type: 'pageBreak' });
        runningPage++;
      }
    }

    // Jika part awal bab belum mencantumkan heading bab, tambahkan otomatis
    if (br.isFirstPartOfChapter !== false && br.chapterHeading) {
      const hasHeadingFirst = blocks.slice(0, 2).some((b) =>
        (b.type === 'heading' || b.type === 'subheading')
        && String(b.text || '').toLowerCase().includes(String(br.chapterHeading).toLowerCase().slice(0, 12))
      );
      if (!hasHeadingFirst) {
        bodyBlocks.push({
          type: 'heading',
          text: br.chapterHeading,
          alignment: 'center'
        });
        tocEntries.push({ label: br.chapterHeading, page: runningPage, level: 1 });
      }
    }

    for (const blk of blocks) {
      if (!blk || !blk.type) continue;
      if (String(blk.type).toLowerCase() === 'pagebreak') {
        const last = bodyBlocks[bodyBlocks.length - 1];
        if (last && String(last.type).toLowerCase() !== 'pagebreak') {
          bodyBlocks.push({ type: 'pageBreak' });
          runningPage++;
        }
        continue;
      }
      if (blk.type === 'heading' && blk.text) {
        tocEntries.push({ label: String(blk.text).trim(), page: runningPage, level: 1 });
      } else if (blk.type === 'subheading' && blk.text) {
        tocEntries.push({ label: `   ${String(blk.text).trim()}`, page: runningPage, level: 2 });
      }
      bodyBlocks.push(blk);
    }
  }

  // Tambahkan Lampiran Inventaris Berkas bila berasal dari analisa folder
  if (folderManifest && Array.isArray(folderManifest.filesMeta) && folderManifest.filesMeta.length > 0) {
    const alreadyHasInv = bodyBlocks.some((b) => b.type === 'heading' && /lampiran.*inventaris|inventaris\s+berkas\s+folder/i.test(String(b.text || '')));
    if (!alreadyHasInv) {
      const last = bodyBlocks[bodyBlocks.length - 1];
      if (last && String(last.type).toLowerCase() !== 'pagebreak') {
        bodyBlocks.push({ type: 'pageBreak' });
        runningPage++;
      }
      const invTitle = `LAMPIRAN: INVENTARIS BERKAS FOLDER (${folderManifest.folderName || 'FOLDER'})`;
      bodyBlocks.push({ type: 'heading', text: invTitle, alignment: 'center' });
      tocEntries.push({ label: invTitle, page: runningPage, level: 1 });
      bodyBlocks.push({
        type: 'paragraph',
        text: `Daftar lengkap ${folderManifest.filesMeta.length} berkas yang dipindai dan dianalisis dalam penyusunan laporan ini:`,
        alignment: 'both'
      });
      bodyBlocks.push({
        type: 'table',
        borderStyle: 'grid',
        headerRow: true,
        colWidthsPct: [7, 43, 12, 12, 26],
        rows: [
          ['No', 'Nama Berkas / Jalur', 'Format', 'Ukuran', 'Status Ekstraksi'],
          ...folderManifest.filesMeta.slice(0, 60).map((f, idx) => [
            String(idx + 1),
            String(f.relativePath || f.name || '-'),
            String(f.kind || 'file').toUpperCase(),
            `${f.sizeKb || 1} KB`,
            String(f.summaryLabel || (f.hasText ? 'Terekstrak' : 'Metadata'))
          ])
        ]
      });
    }
  }

  const finalBlocks = [];
  const schoolName = schoolProfile?.schoolName || 'SMK IT Al-Hawari';
  const todayStr = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });

  // Halaman Sampul
  if (safeBp.includeCover) {
    finalBlocks.push(
      { type: 'heading', text: safeBp.documentType || 'DOKUMEN RESMI', alignment: 'center' },
      { type: 'subheading', text: safeBp.subtitle || '', alignment: 'center' },
      { type: 'divider' },
      {
        type: 'identityTable',
        rows: [
          { label: 'Judul Dokumen', value: `: ${safeBp.title}` },
          { label: 'Instansi / Unit', value: `: ${schoolName}` },
          { label: 'Tanggal Penyusunan', value: `: ${todayStr}` },
          ...(folderManifest ? [{ label: 'Sumber Folder Analisis', value: `: ${folderManifest.folderName} (${folderManifest.extractedCount} berkas)` }] : []),
          { label: 'Target Cakupan', value: `: ${runningPage} halaman terstruktur` }
        ]
      },
      { type: 'pageBreak' }
    );
  }

  // Halaman Daftar Isi Otomatis
  if (safeBp.includeToc && tocEntries.length > 0) {
    finalBlocks.push({ type: 'heading', text: 'DAFTAR ISI', alignment: 'center' });
    const dedupToc = [];
    const seenLbl = new Set();
    for (const item of tocEntries) {
      const k = `${item.label.trim().toLowerCase()}|${item.page}`;
      if (seenLbl.has(k)) continue;
      seenLbl.add(k);
      dedupToc.push(item);
    }
    finalBlocks.push({
      type: 'table',
      borderStyle: 'none',
      headerRow: false,
      colWidthsPct: [84, 16],
      rows: dedupToc.slice(0, 80).map((e) => [e.label, `Hal. ${e.page}`])
    });
    finalBlocks.push({ type: 'pageBreak' });
  }

  finalBlocks.push(...bodyBlocks);

  return {
    documentKind: 'long_document',
    targetUnit: schoolProfile?.unitId || 'smk',
    title: safeBp.title,
    letterTitle: safeBp.title,
    hideKop: safeBp.hideKop,
    hideNomor: safeBp.hideNomor,
    hideMetaRecipient: safeBp.hideMetaRecipient,
    hideSignature: safeBp.hideSignature,
    tanggalSurat: todayStr,
    signer: {
      city: schoolProfile?.city || 'Garut',
      date: todayStr,
      title: schoolProfile?.principalTitle || 'Kepala Sekolah',
      name: schoolProfile?.principalName || 'Dian Nurhamdani, S.Pd.',
      nip: schoolProfile?.principalNip || '-'
    },
    pageSetup: {
      paperSize: safeBp.paperSize || 'a4',
      orientation: safeBp.orientation || 'portrait',
      margins: { top: 2.5, bottom: 2.5, left: 3.0, right: 2.5 },
      fontFamily: safeBp.fontFamily || 'Times New Roman',
      fontSize: safeBp.fontSize || '12',
      lineSpacing: safeBp.lineSpacing || '1.5',
      paragraphSpacing: '6',
      showKop: !safeBp.hideKop,
      pageNumbering: { enabled: true, position: 'bottom-center', format: 'decimal', startAt: 1 }
    },
    blocks: finalBlocks,
    tembusan: []
  };
}

/**
 * Orkestrasi penuh pembuatan dokumen panjang (6 s.d. 100 halaman) & laporan analisa folder multi-tahap.
 */
export async function generateLongDocumentMultiStage({
  userMessage = '',
  targetPages = 15,
  documentProfile = 'long_document',
  attachments = [],
  folderManifest = null,
  schoolProfile = null,
  preferredApiId = null,
  conversationHistory = [],
  signal = null,
  onProgress = null,
  aiCaller
} = {}) {
  if (typeof aiCaller !== 'function') {
    throw new Error('Mesin pemanggil AI (aiCaller) belum tersedia.');
  }
  const safeTargetPages = Math.min(MAX_LONG_DOC_PAGES, Math.max(4, Number(targetPages) || 15));
  const schoolName = schoolProfile?.schoolName || 'SMK IT Al-Hawari';
  const safeAtts = Array.isArray(attachments) ? attachments : [];
  const hasVisualAssets = safeAtts.some((a) =>
    a?.needsOcr || (Array.isArray(a?.ocrImages) && a.ocrImages.length > 0) || (a?.base64Data && !String(a?.extractedText || '').trim())
  );

  // TAHAP 1: Rancang Master Blueprint
  onProgress?.({
    phase: 'blueprint',
    percent: 6,
    label: `Merancang struktur & kerangka dokumen (${safeTargetPages} halaman)...`
  });

  const blueprintContext = buildFolderSynthesisContext(safeAtts, folderManifest, { maxTotalChars: 34000 });
  const blueprintSystemPrompt = `
Kamu adalah Arsitek Dokumen & Analis Data Sekolah senior yang merancang kerangka dokumen panjang hingga ${MAX_LONG_DOC_PAGES} halaman.
Kembalikan HANYA JSON valid sesuai skema berikut:
{
  "title": "JUDUL DOKUMEN KAPITAL",
  "subtitle": "Subjudul penjelasan dokumen",
  "documentType": "LAPORAN ANALISIS | PROPOSAL | SOP | PANDUAN | MAKALAH | SK LENGKAP",
  "targetPages": ${safeTargetPages},
  "includeCover": true,
  "includeToc": true,
  "hideKop": true,
  "hideNomor": true,
  "hideMetaRecipient": true,
  "chapters": [
    {
      "title": "BAB I PENDAHULUAN",
      "targetPages": 3,
      "sections": ["1.1 Latar Belakang", "1.2 Tujuan"],
      "includeTable": true,
      "tableTopic": "Ringkasan data terkait",
      "sourceFileNames": ["nama_berkas_relevan.pdf"]
    }
  ]
}
Pastikan jumlah targetPages seluruh chapters mendekati ${safeTargetPages} halaman. Untuk ${safeTargetPages} halaman, buat cukup banyak bab & sub-bahasan terperinci.
`.trim();

  const blueprintUserPrompt = `
PERMINTAAN PENGGUNA:
"${userMessage}"

PROFIL DOKUMEN: ${documentProfile}
TARGET JUMLAH HALAMAN: ${safeTargetPages} halaman (skala 1 s.d. 100)
UNIT SEKOLAH: ${schoolName} (Kepala Sekolah: ${schoolProfile?.principalName || 'Dian Nurhamdani, S.Pd.'})
${blueprintContext ? `\nDATA BERKAS / FOLDER SUMBER:\n${blueprintContext}` : ''}

Buat Master Blueprint JSON yang terstruktur tajam dan patuh 100% pada arahan pengguna.
`.trim();

  let rawBlueprint = {};
  try {
    const bpRaw = await aiCaller({
      prompt: blueprintUserPrompt,
      systemPrompt: blueprintSystemPrompt,
      preferredApiId,
      attachments: safeAtts.length > 0 && hasVisualAssets ? safeAtts.slice(0, 6) : null,
      preferGeminiForMultimodal: hasVisualAssets,
      timeoutMs: 45000,
      maxOutputTokens: 8192,
      conversationHistory: (conversationHistory || []).slice(-4),
      signal
    });
    rawBlueprint = extractJsonStringFromRaw(bpRaw);
  } catch (err) {
    if (signal?.aborted) throw err;
    rawBlueprint = {};
  }

  const blueprint = normalizeLongDocBlueprint(rawBlueprint, {
    requestedPages: safeTargetPages,
    fallbackTitle: folderManifest
      ? `LAPORAN ANALISIS FOLDER ${String(folderManifest.folderName || 'DOKUMEN').toUpperCase()}`
      : 'DOKUMEN LENGKAP SEKOLAH',
    folderManifest,
    userMessage
  });

  const batches = splitBlueprintIntoGenerationBatches(blueprint, DEFAULT_PAGES_PER_BATCH);
  const batchResults = [];
  const rollingSummaries = [];

  // TAHAP 2: Generasi konten per batch secara berurutan
  const batchSystemPrompt = `
Kamu adalah Penulis Dokumen Resmi & Analis Senior berbahasa Indonesia PUEBI yang menyusun isi dokumen secara MENDALAM, LENGKAP, FAKTUAL, dan SIAP CETAK (bukan ringkasan pendek!).
Kembalikan HANYA JSON valid:
{
  "batchSummary": "Ringkasan 2 kalimat apa saja yang sudah dibahas di bagian ini agar bab berikutnya konsisten.",
  "blocks": [
    { "type": "heading", "text": "JUDUL BAB (opsional jika bagian awal bab)", "alignment": "center" },
    { "type": "subheading", "text": "Sub-judul Bagian (mis. 2.1 Analisis Berkas A)", "alignment": "left" },
    { "type": "paragraph", "text": "Paragraf uraian yang kaya data, analitis, dan formal...", "alignment": "both" },
    { "type": "list", "listStyle": "decimal", "items": ["Poin rinci 1", "Poin rinci 2"] },
    { "type": "table", "borderStyle": "grid", "rows": [["Kolom 1", "Kolom 2"], ["Data", "Nilai"]] },
    { "type": "pageBreak" }
  ]
}
ATURAN PENULISAN KETAT:
- JANGAN menyingkat isi dengan "..." atau "dan seterusnya". Tulis paragraf analitis penuh, detail angka, nama berkas, fakta dokumen, dan tabel bila perlu.
- Sisipkan "{ \\"type\\": \\"pageBreak\\" }" di antara sub-bahasan besar untuk memenuhi target halaman bagian ini.
- Dilarang mengarang angka palsu bila ada data berkas/folder; rujuk fakta nyata dari berkas.
`.trim();

  for (let idx = 0; idx < batches.length; idx++) {
    if (signal?.aborted) {
      throw new Error('Pembuatan dokumen dibatalkan oleh pengguna.');
    }
    const batch = batches[idx];
    const pct = Math.min(92, Math.round(10 + ((idx + 1) / Math.max(1, batches.length)) * 80));
    onProgress?.({
      phase: 'batch',
      current: idx + 1,
      total: batches.length,
      percent: pct,
      label: `Menulis Bagian ${idx + 1}/${batches.length}: ${batch.chapterHeading} (Hal. ${batch.pageStart}-${batch.pageEnd})`
    });

    const batchContext = buildFolderSynthesisContext(safeAtts, folderManifest, {
      maxTotalChars: 42000,
      focusFileNames: batch.sourceFileNames
    });

    const rollingCtx = rollingSummaries.length > 0
      ? `\nRINGKASAN BAGIAN YANG SUDAH DITULIS SEBELUMNYA (JANGAN DIULANG, LANJUTKAN ALURNYA):\n${rollingSummaries.slice(-4).map((s, si) => `- Bagian ${rollingSummaries.length - Math.min(4, rollingSummaries.length) + si + 1}: ${s}`).join('\n')}`
      : '';

    const batchPrompt = `
DOKUMEN INDUK: ${blueprint.title} (Total target ${blueprint.targetPages} halaman)
ARAHAN PENGGUNA ASLI: "${userMessage}"
BAGIAN SAAT INI: Batch ${idx + 1} dari ${batches.length}
- Bab: ${batch.chapterHeading} (Bagian ${batch.partIndex}/${batch.totalParts})
- Target Ruang Halaman Bagian Ini: ${batch.pagesInBatch} halaman (Hal. ${batch.pageStart} s.d. ${batch.pageEnd}) — tulis sangat substantif (~${batch.pagesInBatch * 350} kata + tabel/daftar bila sesuai)
- Sub-bahasan wajib: ${batch.sections.length > 0 ? batch.sections.join('; ') : 'Uraian mendalam lanjutan bab ini'}
${batch.includeTable ? `- Sertakan minimal 1 tabel terstruktur mengenai: ${batch.tableTopic || batch.chapterHeading}` : ''}
${rollingCtx}
${batchContext ? `\nSUMBER DATA & ISI BERKAS:\n${batchContext}` : ''}

Tulis konten blok JSON secara penuh dan mendalam sekarang.
`.trim();

    let parsedBatch = null;
    for (let attempt = 0; attempt < 2; attempt++) {
      if (signal?.aborted) throw new Error('Pembuatan dokumen dibatalkan oleh pengguna.');
      try {
        const useAttachments = safeAtts.length > 0 && hasVisualAssets && idx === 0;
        const rawBatch = await aiCaller({
          prompt: attempt === 0 ? batchPrompt : `${batchPrompt}\n\nPERINGATAN RETRY: Output sebelumnya gagal di-parse sebagai JSON. Kembalikan HANYA JSON objek murni dengan field "batchSummary" dan array "blocks".`,
          systemPrompt: batchSystemPrompt,
          preferredApiId,
          attachments: useAttachments ? safeAtts.slice(0, 6) : null,
          preferGeminiForMultimodal: useAttachments,
          timeoutMs: 55000,
          maxOutputTokens: 8192,
          signal
        });
        parsedBatch = extractJsonStringFromRaw(rawBatch);
        if (parsedBatch && Array.isArray(parsedBatch.blocks)) break;
      } catch (err) {
        if (signal?.aborted) throw err;
        parsedBatch = null;
      }
    }

    const fallbackBlocks = [
      ...(batch.isFirstPartOfChapter ? [{ type: 'heading', text: batch.chapterHeading, alignment: 'center' }] : []),
      {
        type: 'paragraph',
        text: `Bagian ${batch.partIndex} pada ${batch.chapterHeading} merangkum uraian lanjutan terkait ${batch.sections.join(', ') || blueprint.title}.`,
        alignment: 'both'
      }
    ];

    const normalizedBlocks = normalizeBatchBlocks(
      Array.isArray(parsedBatch?.blocks) && parsedBatch.blocks.length > 0 ? parsedBatch.blocks : fallbackBlocks,
      batch.pagesInBatch
    );

    if (parsedBatch?.batchSummary) {
      rollingSummaries.push(String(parsedBatch.batchSummary).trim());
    } else {
      rollingSummaries.push(`${batch.chapterHeading} (Bagian ${batch.partIndex}/${batch.totalParts})`);
    }

    batchResults.push({
      ...batch,
      blocks: normalizedBlocks
    });
  }

  // TAHAP 3: Rakit draf akhir utuh
  onProgress?.({
    phase: 'assemble',
    percent: 96,
    label: 'Merakit sampul, daftar isi, penomoran halaman, dan lampiran...'
  });

  const letterDraft = assembleLongDocumentDraft(blueprint, batchResults, {
    schoolProfile,
    folderManifest
  });
  const estimatedPages = 1 + (letterDraft.blocks || []).filter((b) => String(b?.type || '').toLowerCase() === 'pagebreak').length;

  onProgress?.({
    phase: 'done',
    percent: 100,
    label: `Selesai (${estimatedPages} halaman tersusun)!`
  });

  const checklist = [
    `Judul Dokumen: ${letterDraft.letterTitle}`,
    `Struktur: ${blueprint.chapters.length} bab (${estimatedPages} halaman siap Word Pro)`,
    ...(folderManifest ? [`Sumber Folder: "${folderManifest.folderName}" (${folderManifest.extractedCount} berkas dianalisis)`] : []),
    'Dilengkapi Sampul, Daftar Isi berhalaman, dan Nomor Halaman otomatis'
  ];

  return {
    intent: 'create_letter',
    reply: `Dokumen "${letterDraft.letterTitle}" telah selesai disusun dalam ${blueprint.chapters.length} bab (${estimatedPages} halaman terstruktur${folderManifest ? `, hasil analisis ${folderManifest.extractedCount} berkas dari "${folderManifest.folderName}"` : ''}) dan siap diterapkan di Word Pro.`,
    checklist,
    followUpQuestion: '',
    quickReplies: [],
    letterOutline: null,
    letterDraft,
    editPlan: null,
    meta: {
      targetPages: blueprint.targetPages,
      estimatedPages,
      chapterCount: blueprint.chapters.length,
      batchCount: batches.length,
      analyzedFileCount: safeAtts.length
    }
  };
}
