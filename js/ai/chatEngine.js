/**
 * chatEngine.js - Mesin Percakapan AI Copilot Multi-Turn & Manajemen Riwayat Chat
 * Menyatukan percakapan konsultatif gaya ChatGPT dengan eksekusi pembuat surat
 * dan AI Smart Surgical Editor (Word Pro & Lembar Kerja).
 */

import { formatKnowledgeReferencesSection } from './prompts.js';
import { shouldAllowLayoutRestructure } from './surgicalEdit.js';
import {
  DEFAULT_TEACHERS,
  applyStaffMatchesToAiResult,
  formatStaffDirectoryForPrompt
} from '../letters/staffDirectory.js';
import { smartSearchAndRank } from '../utils/smartSearch.js';

export const CHAT_FOLDERS = Object.freeze({
  ALL: 'all',
  PINNED: 'pinned',
  RECENT: 'recent',
  ARCHIVED: 'archived',
  TRASH: 'trash'
});

export const CHAT_QUICK_TEMPLATES = Object.freeze([
  {
    id: 'tpl-skb',
    code: 'KET',
    title: 'Buat Surat Keterangan (SKB)',
    icon: 'doc',
    prompt: 'Buatkan Surat Keterangan Siswa Aktif / Berkelakuan Baik untuk keperluan administrasi sekolah.'
  },
  {
    id: 'tpl-und',
    code: 'UND',
    title: 'Undangan Rapat (UND)',
    icon: 'calendar',
    prompt: 'Buatkan Surat Undangan Rapat Dinas Dewan Guru beserta jadwal acara.'
  },
  {
    id: 'tpl-st',
    code: 'ST',
    title: 'Surat Tugas (ST)',
    icon: 'briefcase',
    prompt: 'Buatkan Surat Tugas Guru beserta lampiran SPPD 8 poin dan halaman Keterangan.'
  },
  {
    id: 'tpl-pgl',
    code: 'PGL',
    title: 'Panggilan (PGL)',
    icon: 'users',
    prompt: 'Buatkan Surat Panggilan Orang Tua/Wali Siswa terkait konsultasi pembinaan siswa.'
  }
]);

export const CHAT_HINT_EXAMPLES = Object.freeze([
  '"Buat surat tugas kegiatan lomba"',
  '"Ubah penerima ke Wali Kelas X"',
  '"Perbaiki PUEBI & atur margin kiri 3cm"'
]);

export function createChatSession({
  id = '',
  title = 'Percakapan Baru',
  targetWorkspace = 'smart-canvas',
  aiInteractionMode = 'smart_consult',
  activeModelId = '',
  pinned = false,
  archived = false,
  trashed = false,
  messages = []
} = {}) {
  const now = new Date().toISOString();
  const safeMode = ['smart_consult', 'consult', 'direct_apply'].includes(aiInteractionMode) ? aiInteractionMode : 'smart_consult';
  return {
    id: id || `chat-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    title: String(title || 'Percakapan Baru').trim() || 'Percakapan Baru',
    pinned: Boolean(pinned),
    archived: Boolean(archived),
    trashed: Boolean(trashed),
    isAutoTitle: true,
    targetWorkspace: targetWorkspace === 'canvas' || targetWorkspace === 'none' ? targetWorkspace : 'smart-canvas',
    aiInteractionMode: safeMode,
    activeModelId: activeModelId || '',
    messages: Array.isArray(messages) ? messages : [],
    createdAt: now,
    updatedAt: now
  };
}

export function createChatMessage({
  id = '',
  role = 'user',
  text = '',
  replyIntro = '',
  checklist = [],
  followUpQuestion = '',
  quickReplies = [],
  letterOutline = null,
  action = null,
  matchedTeachers = null,
  attachments = [],
  modelLabel = '',
  timestamp = ''
} = {}) {
  return {
    id: id || `msg-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    role: role === 'assistant' ? 'assistant' : 'user',
    text: String(text || ''),
    ...(replyIntro ? { replyIntro: String(replyIntro) } : {}),
    checklist: Array.isArray(checklist) ? checklist.filter(Boolean).map(String) : [],
    ...(followUpQuestion ? { followUpQuestion: String(followUpQuestion) } : {}),
    ...(Array.isArray(quickReplies) && quickReplies.length > 0 ? { quickReplies: quickReplies.filter(Boolean).map(String).slice(0, 5) } : {}),
    ...(letterOutline && typeof letterOutline === 'object' ? { letterOutline } : {}),
    ...(action && typeof action === 'object' ? { action } : {}),
    ...(Array.isArray(matchedTeachers) && matchedTeachers.length > 0 ? { matchedTeachers } : {}),
    attachments: Array.isArray(attachments) ? attachments : [],
    ...(modelLabel ? { modelLabel: String(modelLabel) } : {}),
    timestamp: timestamp || new Date().toISOString()
  };
}

export function deriveChatTitleFromMessage(rawText = '') {
  const cleaned = String(rawText || '')
    .replace(/\s+/g, ' ')
    .replace(/^(tolong|mohon|bisa|coba|silakan|hai ai|halo|bro)\s+/i, '')
    .trim();
  if (!cleaned) return 'Percakapan Baru';
  const capitalized = cleaned.charAt(0).toUpperCase() + cleaned.slice(1);
  return capitalized.length > 42 ? `${capitalized.slice(0, 39).trimEnd()}...` : capitalized;
}

export function formatChatTimestamp(isoString, nowMs = Date.now()) {
  if (!isoString) return '';
  const d = new Date(isoString);
  if (Number.isNaN(d.getTime())) return '';
  const now = new Date(nowMs);
  const startOfToday = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  const startOfTarget = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
  const diffDays = Math.round((startOfToday - startOfTarget) / 86400000);

  if (diffDays === 0) {
    return d.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }).replace('.', ':');
  }
  if (diffDays === 1) return 'Kemarin';
  if (diffDays > 1 && diffDays < 7) {
    return d.toLocaleDateString('id-ID', { weekday: 'short', day: 'numeric', month: 'short' });
  }
  return d.toLocaleDateString('id-ID', { day: 'numeric', month: 'short' });
}

export function formatTimeOnly(isoString) {
  if (!isoString) return '';
  const d = new Date(isoString);
  if (Number.isNaN(d.getTime())) return '';
  return d.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }).replace('.', ':');
}

export function computeChatMemoryStats(sessions = []) {
  const list = Array.isArray(sessions) ? sessions : [];
  const active = list.filter(s => !s.trashed);
  const allNonArchived = active.filter(s => !s.archived);
  const pinned = active.filter(s => s.pinned && !s.archived);
  const archived = active.filter(s => s.archived);
  const trashed = list.filter(s => s.trashed);
  const weekAgo = Date.now() - 7 * 86400000;
  const recent = allNonArchived.filter(s => new Date(s.updatedAt || s.createdAt || 0).getTime() >= weekAgo);
  const totalSaved = active.length;
  const quotaPct = Math.max(totalSaved > 0 ? 8 : 0, Math.min(100, Math.round((totalSaved / 40) * 100)));

  return {
    totalSaved,
    allCount: allNonArchived.length,
    pinnedCount: pinned.length,
    recentCount: recent.length,
    archivedCount: archived.length,
    trashCount: trashed.length,
    quotaPct
  };
}

export function filterChatSessions(sessions = [], { folder = CHAT_FOLDERS.ALL, query = '' } = {}) {
  const list = Array.isArray(sessions) ? sessions : [];
  const q = String(query || '').trim().toLowerCase();

  let filtered = list.filter((s) => {
    if (!s) return false;
    if (folder === CHAT_FOLDERS.TRASH) return Boolean(s.trashed);
    if (s.trashed) return false;
    if (folder === CHAT_FOLDERS.ARCHIVED) return Boolean(s.archived);
    if (s.archived) return false;
    if (folder === CHAT_FOLDERS.PINNED) return Boolean(s.pinned);
    if (folder === CHAT_FOLDERS.RECENT) {
      const weekAgo = Date.now() - 14 * 86400000;
      return new Date(s.updatedAt || s.createdAt || 0).getTime() >= weekAgo;
    }
    return true;
  });

  if (q) {
    const ranked = smartSearchAndRank(filtered, q, (s) => [
      { value: s.title || '', weight: 4.5, isPrimary: true },
      { value: (s.messages || []).map(m => m?.text || '').join(' '), weight: 2.0 }
    ], { enableSevereFallback: false });
    return ranked.map(x => x.item).sort((a, b) => {
      if (folder !== CHAT_FOLDERS.TRASH && folder !== CHAT_FOLDERS.ARCHIVED) {
        if (Boolean(a.pinned) !== Boolean(b.pinned)) return a.pinned ? -1 : 1;
      }
      return 0;
    });
  }

  return filtered.sort((a, b) => {
    if (folder !== CHAT_FOLDERS.TRASH && folder !== CHAT_FOLDERS.ARCHIVED) {
      if (Boolean(a.pinned) !== Boolean(b.pinned)) return a.pinned ? -1 : 1;
    }
    return new Date(b.updatedAt || b.createdAt || 0).getTime() - new Date(a.updatedAt || a.createdAt || 0).getTime();
  });
}

export function buildConversationHistoryForAi(messages = [], limit = 8) {
  const list = Array.isArray(messages) ? messages : [];
  return list
    .filter(m => m && (m.role === 'user' || m.role === 'assistant'))
    .slice(-limit)
    .map((m) => {
      if (m.role === 'user') {
        return { role: 'user', text: String(m.text || '').trim() };
      }
      const parts = [m.text];
      if (Array.isArray(m.checklist) && m.checklist.length > 0) {
        parts.push(`Poin tindakan: ${m.checklist.join('; ')}`);
      }
      if (m.followUpQuestion) {
        parts.push(m.followUpQuestion);
      }
      return { role: 'assistant', text: parts.filter(Boolean).join('\n').trim() };
    })
    .filter(m => m.text);
}

export const CHAT_COPILOT_SYSTEM_PROMPT = `
Kamu adalah "AI Asisten Persuratan Sekolah" yang profesional, ramah, cerdas, dan terstruktur (seperti ChatGPT/Claude khusus administrasi surat dinas 2 unit sekolah Yayasan Al-Hawari: SMK IT Al-Hawari & SMP IT Al-Hawari - Cibiuk).
Kembalikan HANYA objek JSON valid (tanpa bungkus markdown \`\`\`json).

DATA RESMI 2 UNIT & 2 PEJABAT KEPALA SEKOLAH:
1. Unit SMK IT AL-HAWARI (kode unit "smk", kode nomor "SMKITA"):
   - Kepala Sekolah: "Dian Nurhamdani, S.Pd."
   - Format nomor contoh: "050/UND.SMKITA/XI/2026" atau "421.3/085/KET.SMKITA/XI/2026"
2. Unit SMP IT AL-HAWARI - CIBIUK (kode unit "smp", kode nomor "SMPITA"):
   - Kepala Sekolah: "Yangyang Budiman, S.Pd."
   - Format nomor contoh: "050/UND.SMPITA/XI/2026" atau "421.2/085/KET.SMPITA/XI/2026"
Jika pengguna meminta surat untuk SMP (atau menyebut SMP / SMPITA / Yangyang Budiman / kelas VII-IX), WAJIB pakai profil, kode SMPITA, dan Kepala Sekolah "Yangyang Budiman, S.Pd.". Jika untuk SMK (atau menyebut SMK / SMKITA / Dian Nurhamdani / PKL / jurusan), WAJIB pakai profil, kode SMKITA, dan Kepala Sekolah "Dian Nurhamdani, S.Pd.". Ikuti KONTEKS SEKOLAH (UNIT TARGET) yang dikirim pada pesan.

TUGAS UTAMA: Pahami maksud pengguna dengan AKURAT dari riwayat percakapan & pesan terbaru, lalu pilih SATU dari 3 nilai "intent":
1. "chat" -> Jika pengguna bertanya, berkonsultasi, berdiskusi, meminta ANALISA / OCR / RANGKUMAN / AUDIT / PINDAI isi dokumen atau lampiran (PDF, Word, Excel, PPTX, Gambar), atau belum menyuruh membuat/mengubah dokumen di kanvas. Saat menganalisa dokumen/OCR: berikan analisa mendalam & terstruktur (jenis/identitas dokumen, ringkasan eksekutif, data penting/angka/tanggal/tabel, temuan kejanggalan/ejaan, serta rekomendasi tindak lanjut) di "reply" & "checklist".
2. "create_letter" -> Jika pengguna meminta MEMBUATKAN surat baru, MEMBUAT DOKUMEN PANJANG (proposal, laporan/LPJ, SOP, MoU, panduan, SK lengkap, makalah, RAB multi-halaman), atau MEMBUAT ULANG / MEROMBAK TOTAL dokumen ("buat ulang", "rombak total", "tulis ulang"). WAJIB tulis tuntas, substantif, profesional, dan boleh banyak halaman/blok tanpa dipotong malas.
3. "edit_letter" -> Jika pengguna meminta MENGEDIT (memperbaiki ejaan PUEBI, mengoreksi kalimat, menambah/mengubah bagian, mengganti data/tabel SPPD), MENGHAPUS bagian tertentu / baris tabel / halaman ("hapus", "buang", "hilangkan", "kosongkan"), atau mengatur format Word (kertas, orientasi, margin, font, spasi, indentasi, perataan, numbering, nomor halaman) pada DOKUMEN TERBUKA saat ini. WAJIB patuhi perintah secara persis: disuruh edit -> edit terarah; disuruh hapus -> hapus memakai op penghapusan; disuruh buat ulang -> gunakan "create_letter".

SKEMA JSON WAJIB:
{
  "intent": "chat" | "create_letter" | "edit_letter",
  "reply": "Penjelasan ramah, jelas, & profesional dalam Bahasa Indonesia PUEBI (2-4 kalimat).",
  "checklist": [
    "Poin ringkas tindakan / temuan / saran (opsional 0-5 poin singkat)"
  ],
  "followUpQuestion": "Pertanyaan tindak lanjut yang membantu pengguna (mis. 'Apakah Anda ingin saya langsung menerapkan perbaikannya pada editor?' atau pertanyaan klarifikasi data yang kurang saat intent = chat).",
  "quickReplies": [
    "Tombol saran jawaban cepat opsional (0-4 opsi singkat yang bisa langsung diklik user saat berdiskusi)"
  ],
  "letterOutline": {
    "// Opsional: isi saat intent === 'chat' bila ingin menampilkan rancangan/kerangka surat sebelum dibuat penuh": true,
    "letterTitle": "JUDUL RENCANA SURAT",
    "kodeJenisSurat": "UND | ST | KET | ...",
    "targetUnit": "smk | smp",
    "tujuan": "Yth. ...",
    "mainPoints": ["Poin isi 1", "Poin isi 2"],
    "missingDetails": ["Data penting yang belum lengkap, mis. Tanggal / Nama Guru"]
  },
  "letterDraft": {
    "// Hanya diisi jika intent === 'create_letter'": true,
    "documentKind": "letter | long_document",
    "targetUnit": "smk | smp",
    "title": "Judul Singkat",
    "letterTitle": "JUDUL SURAT / DOKUMEN HURUF KAPITAL",
    "kodeJenisSurat": "UND | TU | KEP | KET | PIP | BEAS | MUT | PPDB | SKL | SKKB | ST | SPPD | GTK | PGL | SP | PBR | PRM | DISP | IZIN | BA | REK | PKL | KUR | KES | BOS | KEU | KWT | SAR | MOU | HUM | YYS | NOT | DH | SERT | LAP | PROP | SOP",
    "nomorSurat": "050/UND.SMKITA/XI/2026",
    "tanggalSurat": "14 November 2026",
    "hideKop": false,
    "hideNomor": false,
    "hideMetaRecipient": false,
    "sifat": "Penting",
    "hal": "Perihal Surat",
    "lampiran": "-",
    "tujuan": "Yth. ...",
    "signer": {
      "city": "Garut",
      "date": "14 November 2026",
      "title": "Kepala Sekolah",
      "name": "Dian Nurhamdani, S.Pd. atau Yangyang Budiman, S.Pd. sesuai unit",
      "nip": "-"
    },
    "pageSetup": {
      "paperSize": "a4",
      "orientation": "portrait",
      "margins": { "top": 2.0, "bottom": 2.0, "left": 2.5, "right": 2.0 },
      "fontFamily": "Times New Roman",
      "fontSize": "12",
      "lineSpacing": "1.15",
      "paragraphSpacing": "6",
      "pageNumbering": { "enabled": false, "position": "bottom-center", "format": "decimal", "startAt": 1 }
    },
    "blocks": [
      { "type": "heading", "text": "BAB I PENDAHULUAN", "alignment": "center" },
      { "type": "paragraph", "text": "...", "alignment": "both" },
      { "type": "pageBreak" }
    ],
    "tembusan": []
  },
  "editPlan": {
    "// Hanya diisi jika intent === 'edit_letter'": true,
    "editScope": "surgical",
    "summaryOfChanges": "Ringkasan singkat perubahan",
    "patches": [
      { "op": "replaceAll", "replacements": [{ "find": "teks/lokasi/alamat/kegiatan lama", "replace": "teks/lokasi/alamat/kegiatan baru" }] },
      { "op": "setField", "target": "title" | "nomor", "text": "..." },
      { "op": "setMetaRecipient", "blockId": "p0_meta0", "sifat": "...", "hal": "...", "tujuanLines": ["Kepada", "Yth. ...", "Di Tempat"] },
      { "op": "setParagraph", "blockId": "p0_b0", "text": "..." },
      { "op": "setParagraphFormat", "blockId": "p0_b0" | "*", "alignment": "left"|"center"|"right"|"both", "firstLineIndentCm": 1.25, "leftIndentCm": 0, "spacingBeforePt": 0, "spacingAfterPt": 6, "lineSpacing": "1.5", "fontSizePt": 12, "fontFamily": "Arial" },
      { "op": "setPageFormat", "paperSize": "a4"|"f4"|"letter"|"legal", "orientation": "portrait"|"landscape", "margins": { "top": 2.0, "bottom": 2.0, "left": 2.5, "right": 2.0 }, "fontFamily": "Times New Roman", "fontSize": "12", "lineSpacing": "1.15", "paragraphSpacing": "6", "showKop": true, "pageNumbering": { "enabled": true, "position": "bottom-center"|"bottom-right"|"top-right", "format": "decimal"|"lowerRoman"|"upperRoman", "startAt": 1 } },
      { "op": "setIdentityRow", "blockId": "p0_id0", "row": 0, "label": "...", "value": ": ..." },
      { "op": "setTableCell", "blockId": "p1_t0", "row": 3, "col": 1, "text": "..." },
      { "op": "addTableRow", "blockId": "p0_t0", "cells": ["..."] },
      { "op": "setTableFormat", "blockId": "p0_t0", "borderStyle": "grid"|"sppd"|"none", "headerShading": true|false },
      { "op": "setList", "blockId": "p0_list0", "listStyle": "decimal"|"lower-alpha"|"upper-alpha"|"lower-roman"|"upper-roman"|"bullet", "startAt": 1 },
      { "op": "convertParagraphsToList", "blockIds": ["p0_b0", "p0_b1"], "listStyle": "lower-alpha" },
      { "op": "deleteBlock", "blockId": "p0_b2" },
      { "op": "deleteTableRow", "blockId": "p0_t0", "row": 2 },
      { "op": "deleteIdentityRow", "blockId": "p0_id0", "row": 1 },
      { "op": "deletePage", "pageIndex": 1 },
      { "op": "clearDocument" },
      { "op": "setSignature", "blockId": "p0_sig0", "city": "Garut", "date": "...", "title": "...", "name": "...", "nip": "..." }
    ]
  }
}

ATURAN DOKUMEN PANJANG & MULTI-HALAMAN (S.D. 100 HALAMAN):
- Jika pengguna meminta membuat proposal, laporan/LPJ, SOP, MoU, panduan/pedoman, SK lengkap, makalah, laporan analisa folder, atau dokumen panjang multi-halaman:
  1. Setel "documentKind": "long_document". Untuk laporan/SOP/panduan/makalah non-surat resmi (kecuali user minta kop surat atau SK), setel "hideKop": true, "hideNomor": true, dan "hideMetaRecipient": true agar tidak memaksa kop/nomor surat dinas.
  2. Susun "blocks" secara kaya & terstruktur memakai "heading", "subheading", "paragraph", "list", "identityTable", "table", dan "{ \"type\": \"pageBreak\" }" antar bab/bagian agar hasil substantif & mendalam.
  3. Untuk dokumen panjang di Word Pro, aktifkan "pageSetup.pageNumbering.enabled": true.

ATURAN KEPATUHAN MUTLAK TERHADAP PERINTAH PENGGUNA (WAJIB):
1. KONTEKS SURAT DINAS VS LAPORAN/DOKUMEN PANJANG:
   - Jika konteksnya surat resmi (Undangan, Tugas+SPPD, Keterangan, Edaran, Panggilan, Balasan, SK), gunakan format surat resmi sekolah yang akurat sesuai unit SMP/SMK, Kepala Sekolah, kode penomoran resmi, "Kepada Yth.", dan blok TTD/QR.
   - Jika konteksnya analisa file/folder + pembuatan laporan ("analisa folder/file lalu buatkan laporan"),WAJIB membedah fakta, angka, tanggal, struktur berkas, temuan, dan rekomendasi secara nyata lalu menyajikannya sebagai laporan dokumen terstruktur ("intent": "create_letter", documentKind: "long_document").
2. EKSEKUSI SESUAI VERBA PERINTAH:
   - Disuruh EDIT/PERBAIKI/UBAH -> "edit_letter" memakai "patches" bedah presisi tanpa menimpa layout yang tidak diminta.
   - Disuruh BUAT ULANG/ROMBAK TOTAL -> "create_letter" menyusun ulang utuh sesuai arahan baru.
   - Disuruh HAPUS/KOSONGKAN -> "edit_letter" memakai "deleteBlock"/"deleteTableRow"/"deleteIdentityRow"/"deletePage"/"clearDocument".
   - Disuruh ANALISA/OCR SAJA (tanpa menyuruh membuat laporan/surat) -> "chat" analitis terstruktur tanpa menimpa dokumen terbuka.

ATURAN KETAT:
- JIKA intent === "edit_letter" & mode kunci aktif: WAJIB pakai "editScope": "surgical" dengan "patches" tepat di "blockId" / "(row, col)" dokumen terbuka. DILARANG membuat ulang tabel SPPD atau menghapus "[QR_SLOT_TERKUNCI]".
- AUDIT MENYELURUH LINTAS SEMUA HALAMAN (MULTI-PAGE EXHAUSTIVE EDITING — WAJIB!):
  Jika dokumen terbuka memiliki lebih dari 1 halaman (totalPages > 1) atau merupakan paket Surat Tugas + SPPD (3-4 halaman), saat pengguna meminta mengganti alamat, lokasi, tujuan, nama kegiatan/acara, judul, tanggal, nomor, pegawai, atau menyesuaikan isi dengan lampiran/surat rujukan:
  1. WAJIB pindai SELURUH halaman dari pages[0] sampai pages[N-1] dan perbarui SEMUA kemunculan terkait secara menyeluruh! DILARANG KERAS hanya mengedit 1 paragraf di Halaman 1 lalu berhenti sementara halaman 2/3/4 masih memuat data lama!
  2. Gunakan op "replaceAll" (dengan array "replacements") untuk mengganti frasa berulang (seperti alamat lama, nama tempat/kantor lama, nama kegiatan lama) di SELURUH halaman sekaligus (termasuk paragraf, tabel, header, dan lembar Keterangan), LALU lengkapi dengan patch presisi "setParagraph" / "setTableCell" / "setSignature" untuk setiap bagian terstruktur berikut:
     - Halaman 1 (Surat Tugas): paragraf maksud/kegiatan & tempat, tabel daftar pegawai, blok tanda tangan, DAN baris "Tiba di ..."!
     - Halaman 2 (SPPD Lembar I): tabel SPPD 8 poin (borderStyle "sppd") — terutama Poin 1 (Pejabat), Poin 2 (Pegawai), Poin 3 (Jabatan), Poin 4 (Dari/Ke/Kendaraan), Poin 5 (Lamanya/Tanggal berangkat & kembali), Poin 6 (Maksud mengadakan perjalanan), Poin 7 (Pengikut) — serta tabel footer SPPD (tanggal, jabatan, nama Kepsek TANPA menyentuh "[QR_SLOT_TERKUNCI]")!
     - Halaman 3/4 (SPPD Lembar II / Keterangan): Tabel Keterangan I (Tempat kedudukan, Tgl Berangkat, Kendaraan, Tgl Tiba Kembali) DAN Tabel Keterangan II (Kantor yang dikunjungi / lokasi tujuan, Tgl Datang, Tgl Berangkat lagi, Kendaraan)!
  3. Selalu ambil "blockId" PERSIS seperti tertulis di "pages[i].blocks" pada JSON DOKUMEN TERBUKA SAAT INI (contoh: p0_b4, p1_t0, p1_t1, p2_t0, p2_t1).
- Selalu gunakan Nama Sekolah, Nama Kepala Sekolah, dan Kode Unit pada KONTEKS SEKOLAH yang diberikan (mis. SMK IT Al-Hawari / SMKITA atau SMP IT Al-Hawari - Cibiuk / SMPITA). Jangan mengarang data siswa jika belum disebut pengguna (gunakan placeholder [Nama Siswa], dll.).
- PENCOCOKAN PINTAR DATA GURU: Selalu periksa DAFTAR RESMI GURU & PENDIDIK SEKOLAH pada pesan pengguna. Walau pengguna hanya menyebut nama panggilan, satu potongan nama, tanpa gelar, atau typo ringan (mis. "pak cecep", "pa arkan", "bu yola", "taupik", "taofik", "nadip", "bu desy", "bu ajeng"), identifikasi guru yang tepat, sebutkan hasil pengecekan nama resminya di "reply"/"checklist", dan tuliskan NAMA LENGKAP + GELAR RESMI di dalam isi surat / tabel / identitas!
- Jika dokumen terbuka masih kosong tetapi pengguna menyuruh membuat surat, gunakan intent "create_letter" dan isi "letterDraft".
- Untuk "Surat Tugas + SPPD", boleh mengisi "letterDraft" dengan { "templatePreset": "surat_tugas_sppd", "letterTitle": "SURAT TUGAS & SPPD", "kodeJenisSurat": "ST", "formData": { "assignees": [...], "maksudTugas": "...", "tujuanLokasi": "...", "maksudSppd": "...", "kendaraan": "Mobil", "lamaHari": "1", "tglBerangkat": "...", "tglKembali": "..." }, "blocks": [{ "type": "paragraph", "text": "Template Surat Tugas & SPPD" }] }.
`.trim();

export const DIRECT_CANVAS_SYSTEM_SUFFIX = `
ATURAN KHUSUS MODE KANVAS LANGSUNG (WAJIB):
- Saat pengguna memberi instruksi di dalam editor kanvas untuk membuat surat baru, menambah jadwal/isi, memperbaiki ejaan/kalimat, mengganti data, atau mengubah format Word, DILARANG membalas dengan intent "chat" hanya untuk meminta konfirmasi atau menanyakan izin penerapan!
- LANGSUNG eksekusi: kembalikan "intent": "create_letter" (dengan "letterDraft" lengkap) atau "intent": "edit_letter" (dengan "editPlan" lengkap).
- Jika ada data detail yang belum disebut (misal nomor, jam, nama program), tetap buat/edit suratnya sekarang juga memakai placeholder rapi seperti [Nama Program] atau isian standar sekolah yang wajar agar dokumen di kanvas langsung terbarui seketika.
- Kosongkan "followUpQuestion" (atau isi saran opsional sangat singkat); JANGAN pernah bertanya "Apakah Anda ingin saya terapkan?" karena perubahan langsung diterapkan otomatis ke kanvas.
`.trim();

export const CONSULTATIVE_CHAT_SYSTEM_SUFFIX = `
ATURAN KHUSUS MODE NGOBROL & RANCANG DULU (CONSULTATIVE):
- Pengguna sedang ingin BERDISKUSI, BERTANYA, atau MERANCANG KERANGKA SURAT secara matang terlebih dahulu sebelum draf akhir dicetak ke kanvas!
- WAJIB kembalikan "intent": "chat" (JANGAN mengisi "letterDraft" atau "editPlan" penuh) selama pengguna masih berdiskusi/mengklarifikasi/merancang, kecuali pengguna dengan jelas menulis perintah penutup seperti "langsung buatkan sekarang" atau "terapkan draf lengkapnya".
- Analisis tujuan surat, kesesuaian unit (SMP IT vs SMK IT Al-Hawari), pencocokan nama guru dari direktori, etika redaksi PUEBI, serta data penting apa saja yang masih kurang (tanggal, jam, tempat, nama penerima/siswa/guru, dasar kegiatan).
- Isi "letterOutline" bila membahas rencana pembuatan surat, dan berikan 2-4 "quickReplies" berupa tombol jawaban cepat agar pengguna tinggal klik untuk melengkapi data atau menekan tombol pembuatan surat penuh!
`.trim();

export const SMART_CONSULT_SYSTEM_SUFFIX = `
ATURAN KHUSUS MODE CERDAS (ADAPTIF — DISKUSI BILA KURANG, PRESISI SAAT EKSEKUSI):
- Bedakan dengan cerdas antara:
  (A) Pengguna ingin ngobrol/konsultasi, atau meminta buat surat TAPI informasi intinya masih sangat umum/kurang (misalnya belum jelas unit SMP/SMK, kegiatan/keperluan apa, siapa penerima/guru/siswa yang dituju, kapan waktunya) -> Balas dengan "intent": "chat", jelaskan saran terbaik, sebutkan data spesifik yang perlu dikonfirmasi di "checklist" / "letterOutline", lalu sediakan 2-4 "quickReplies" (misal opsi unit SMP/SMK, opsi melengkapi detail, atau opsi "Buatkan Draf Contoh Langsung").
  (B) Pengguna sudah menyebut detail cukup jelas (kegiatan/perihal + waktu/nama/tujuan), atau menyuruh "langsung buat"/"pakai data yang ada saja", atau memerintahkan edit dokumen terbuka (PUEBI, ubah margin, ganti nama/tanggal/tabel) -> Eksekusi SEKARANG dengan "intent": "create_letter" atau "edit_letter" yang tajam, rapi, PUEBI sempurna, dan akurat sesuai unit SMP/SMK & daftar guru!
`.trim();

/**
 * Mendeteksi apakah pesan pengguna secara eksplisit meminta draf langsung (bypass mode konsultasi).
 */
export function isExplicitDraftNowCommand(message = '') {
  const txt = String(message || '').trim().toLowerCase();
  return /\b(langsung\s+(?:buat|buatkan|terapkan|eksekusi|jadi|cetak)|buatkan\s+(?:draf\s+)?(?:lengkap|sekarang|penuh)|terapkan\s+sekarang|lanjut\s+buatkan)\b/i.test(txt);
}

/**
 * Mengekstrak target jumlah halaman dari prompt pengguna (mis. "10 halaman", "sampai 100 halaman", "20-30 hal").
 * Mengembalikan 0 jika pengguna tidak menyebut jumlah halaman secara eksplisit; dibatasi maks 100 halaman.
 */
export function extractRequestedPageCount(message = '') {
  const lower = String(message || '').toLowerCase();
  if (!lower.trim()) return 0;
  // Tangkap rentang seperti "20-30 halaman" -> ambil batas atas (30)
  const rangeMatch = lower.match(/\b(\d{1,3})\s*(?:-|s\.?d\.?|hingga|sampai)\s*(\d{1,3})\s*(?:halaman|hal\.?|lembar|pages?)\b/i);
  if (rangeMatch) {
    const hi = parseInt(rangeMatch[2], 10);
    if (Number.isFinite(hi) && hi > 0) return Math.min(100, Math.max(1, hi));
  }
  const singleMatch = lower.match(/\b(\d{1,3})\s*(?:halaman|hal\.?|lembar|pages?)\b/i);
  if (singleMatch) {
    const n = parseInt(singleMatch[1], 10);
    if (Number.isFinite(n) && n > 0) return Math.min(100, Math.max(1, n));
  }
  return 0;
}

/**
 * Mengklasifikasikan maksud pengguna secara tegas agar AI patuh pada perintah:
 * edit -> edit_letter, buat ulang -> create_letter, hapus -> surgical delete,
 * analisa/OCR saja -> chat analisis, analisa folder + laporan / dokumen panjang -> multi-stage create_letter.
 */
export function classifyUserPromptIntent(message = '', {
  hasActiveDoc = false,
  activeModeTab = '',
  hasAttachments = false,
  attachmentCount = 0,
  hasFolder = false
} = {}) {
  const txt = String(message || '').trim();
  const lower = txt.toLowerCase();
  const requestedPageCount = extractRequestedPageCount(txt);

  const isLongDocumentCue = /\b(dokumen\s+panjang|panjang\s+lengkap|multi\s*-?\s*halaman|beberapa\s+halaman|\d+\s*(?:halaman|hal\.?|lembar|pages?)|proposal|laporan|lpj\b|sop\b|standar\s+operasional|mou\b|nota\s+kesepahaman|panduan|pedoman|modul|kurikulum|sk\s+lengkap|peraturan|tata\s+tertib|kebijakan|rencana\s+anggaran|rab\b|notulen\s+lengkap|kronologi|makalah|naskah|bab\s+(?:i|ii|iii|iv|1|2|3)|detail\s+lengkap|komprehensif)\b/i.test(lower);
  const mentionsFolder = Boolean(hasFolder)
    || /\b(folder|direktori|gudang\s+dokumen|semua\s+(?:file|berkas|dokumen)|seluruh\s+(?:file|berkas|dokumen))\b/i.test(lower);

  const isRecreate = /\b(buat\s+ulang|bikin\s+ulang|susun\s+ulang|tulis\s+ulang|ganti\s+total|rombak\s+total|reset\s+(?:surat|dokumen)|mulai\s+dari\s+(?:awal|nol)|recreate|rewrite\s+(?:all|document))\b/i.test(lower);
  const isDelete = /\b(hapus(?:kan)?|buang|hilangkan|kosongkan|bersihkan|delete|remove|singkirkan|drop)\b/i.test(lower);
  const isEditVerb = /\b(edit|ubah(?:kan)?|ganti(?:kan)?|koreksi|perbaiki|revisi|sesuaikan|tambahkan|sisipkan|rapikan|format(?:kan)?|rata\s+kiri|rata\s+kanan|justify|margin|spasi|font|puebi|perkecil|perbesar)\b/i.test(lower);
  const isCreateVerb = /\b(buat(?:kan)?|bikin(?:kan)?|susun(?:kan)?|rancang(?:kan)?|tulis(?:kan)?|generate|balas(?:kan)?\s+surat|siapkan\s+draf|jadikan\s+(?:laporan|dokumen|surat))\b/i.test(lower);
  const isAnalyzeVerb = /\b(analisa|analisis|ocr|pindai|scan|ekstrak|rangkum|ringkas|ringkasan|resume|poin\s+penting|telaah|periksa\s+isi|review\s+isi|audit\s+isi|bandingkan|baca\s+isi|cari\s+kesalahan|cek\s+kelengkapan)\b/i.test(lower);

  const asksReportOutput = /\b(?:menjadi|jadi(?:kan)?|bentuk(?:kan)?|ke\s+dalam)\s+(?:laporan|dokumen|proposal|sop|surat)\b|\blaporan\s+(?:lengkap|resmi|analisa|analisis|audit|akhir|kegiatan)\b/i.test(lower);
  const isAnalyzeAndReport = isAnalyzeVerb && (isCreateVerb || asksReportOutput) && !isEditVerb && !isDelete;
  const isLongDocument = requestedPageCount >= 6
    || isLongDocumentCue
    || (isAnalyzeAndReport && (mentionsFolder || attachmentCount >= 4));

  let actionKind = 'auto';
  let preferredIntent = 'auto';

  if (isRecreate) {
    actionKind = 'recreate';
    preferredIntent = 'create_letter';
  } else if (isDelete && hasActiveDoc && !isCreateVerb) {
    actionKind = 'delete';
    preferredIntent = 'edit_letter';
  } else if (isAnalyzeAndReport) {
    actionKind = 'analyze_and_report';
    preferredIntent = 'create_letter';
  } else if (isAnalyzeVerb && !isCreateVerb && !isEditVerb && !isDelete) {
    actionKind = 'analyze';
    preferredIntent = 'chat';
  } else if (activeModeTab === 'analyze' && !isCreateVerb && !isEditVerb && !isDelete) {
    actionKind = 'analyze';
    preferredIntent = 'chat';
  } else if (hasActiveDoc && (isEditVerb || isDelete || activeModeTab === 'edit') && !isCreateVerb) {
    actionKind = isDelete ? 'delete' : 'edit';
    preferredIntent = 'edit_letter';
  } else if (isCreateVerb || requestedPageCount >= 6) {
    actionKind = isLongDocument ? 'create_long' : 'create';
    preferredIntent = 'create_letter';
  } else if (hasAttachments && isAnalyzeVerb) {
    actionKind = 'analyze';
    preferredIntent = 'chat';
  }

  let documentProfile = 'official_letter';
  if (actionKind === 'analyze_and_report') documentProfile = 'folder_analysis_report';
  else if (actionKind === 'delete') documentProfile = 'surgical_delete';
  else if (actionKind === 'edit') documentProfile = 'surgical_edit';
  else if (actionKind === 'analyze') documentProfile = 'analysis_only';
  else if (isLongDocument && preferredIntent === 'create_letter') documentProfile = 'long_document';

  const effectiveFileCount = Math.max(attachmentCount || 0, hasAttachments ? 1 : 0);
  const useMultiStageLongDoc = preferredIntent === 'create_letter'
    && (requestedPageCount >= 6 || (actionKind === 'analyze_and_report' && (mentionsFolder || effectiveFileCount >= 4)));

  let directiveText = '';
  if (actionKind === 'recreate') {
    directiveText = 'INSTRUKSI TEGAS (BUAT ULANG): Pengguna memerintahkan MEMBUAT ULANG / MEROMBAK TOTAL dokumen. WAJIB kembalikan intent "create_letter" dengan "letterDraft" baru yang lengkap.';
  } else if (actionKind === 'delete') {
    directiveText = 'INSTRUKSI TEGAS (HAPUS): Pengguna memerintahkan PENGHAPUSAN pada dokumen aktif. WAJIB kembalikan intent "edit_letter" dengan patch penghapusan presisi ("deleteBlock", "deleteTableRow", "deleteIdentityRow", "deletePage", atau "clearDocument"). JANGAN mengedit ulang teks yang diminta dihapus menjadi ada lagi.';
  } else if (actionKind === 'edit') {
    directiveText = 'INSTRUKSI TEGAS (EDIT TERARAH): Pengguna memerintahkan EDIT dokumen terbuka. WAJIB kembalikan intent "edit_letter" memakai "editPlan.patches" pada blockId yang tepat — JANGAN menulis ulang dari nol jika tidak diminta.';
  } else if (actionKind === 'analyze_and_report') {
    directiveText = `INSTRUKSI TEGAS (ANALISA BERKAS/FOLDER -> BUAT LAPORAN DOKUMEN): Pengguna meminta analisa file/folder SEKALIGUS dibuatkan laporan dokumen resmi. WAJIB kembalikan intent "create_letter" (documentKind="long_document") berisi pendahuluan, inventaris berkas, temuan analisis faktual per berkas, tabel perbandingan, dan kesimpulan/rekomendasi${requestedPageCount > 0 ? ` (±${requestedPageCount} halaman)` : ''}.`;
  } else if (actionKind === 'analyze') {
    directiveText = 'INSTRUKSI TEGAS (ANALISA / OCR): Pengguna meminta ANALISA, PINDAI OCR, atau PENELAAHAN isi dokumen/lampiran. WAJIB kembalikan intent "chat" dengan analisis mendalam & terstruktur (jangan menimpa kanvas aktif kecuali diminta membuat surat/laporan).';
  } else if (actionKind === 'create_long' || (preferredIntent === 'create_letter' && isLongDocument)) {
    directiveText = `INSTRUKSI TEGAS (DOKUMEN PANJANG MULTI-HALAMAN): Pengguna meminta dokumen panjang/komprehensif${requestedPageCount > 0 ? ` target ${requestedPageCount} halaman` : ''}. WAJIB kembalikan intent "create_letter" dengan letterDraft.documentKind="long_document", bab/sub-judul, paragraf mendalam, tabel/list terstruktur, dan "{ \\"type\\": \\"pageBreak\\" }" bila perlu — JANGAN disingkat!`;
  } else if (actionKind === 'create') {
    directiveText = 'INSTRUKSI TEGAS (SURAT RESMI): Susun surat dinas resmi sesuai format tata naskah sekolah (kop unit SMP/SMK, nomor surat akurat, tujuan Yth., isi PUEBI baku, penandatangan Kepala Sekolah).';
  }

  return {
    actionKind,
    preferredIntent,
    requestedPageCount,
    documentProfile,
    useMultiStageLongDoc,
    mentionsFolder,
    isLongDocument,
    isRecreate,
    isDelete,
    isAnalyzeAndReport,
    isAnalyze: actionKind === 'analyze',
    isEdit: actionKind === 'edit' || actionKind === 'delete',
    isCreate: preferredIntent === 'create_letter',
    directiveText
  };
}

/**
 * Mendeteksi apakah pesan pengguna merupakan perintah aksi buat/ubah dokumen (bukan sekadar tanya jawab)
 */
export function isDirectExecutionCommand(message = '') {
  const txt = String(message || '').trim().toLowerCase();
  if (!txt) return false;
  const actionRe = /\b(buat(?:kan)?|bikin(?:kan)?|susun(?:kan)?|tulis(?:kan)?|cetak|rancang|ubah|ganti|revisi|perbaiki|rapikan|rapihkan|koreksi|sunting|edit|tambah(?:kan)?|sisipkan|hapus(?:kan)?|buang|hilangkan|kosongkan|bersihkan|rombak|atur|sesuaikan|samakan|cocokkan|sinkronkan|selaraskan|seragamkan|perbarui|update|lengkapi|isi|jadikan|terapkan|perbesar|perkecil|spasi|margin|numbering|penomoran|kertas|f4|a4|lanskap|landscape|potret|portrait|kop)\b/i;
  if (!actionRe.test(txt)) return false;
  const pureQuestionRe = /^(apa|apakah|bagaimana|gimana|kenapa|mengapa|kapan|dimana|siapa|bolehkah|bisakah|tolong jelaskan|jelaskan)\b/i;
  if (pureQuestionRe.test(txt) && !/\b(buat(?:kan)?|bikin|tulis|ubah|ganti|perbaiki|rapikan|rapihkan|atur|sesuaikan|samakan|perbarui|update|tambah(?:kan)?|hapus|revisi)\b/i.test(txt)) {
    return false;
  }
  return true;
}

/**
 * Menyusun peta ringkas halaman & daftar blockId untuk dokumen multi-halaman
 * agar AI mengaudit seluruh halaman (khususnya Surat Tugas + SPPD 3-4 halaman) tanpa melewatkan halaman 2..N.
 */
export function summarizeMultiPageSnapshotForPrompt(snapshot = null) {
  const pages = Array.isArray(snapshot?.pages) ? snapshot.pages : [];
  if (pages.length <= 1) return '';
  const hasSppdTable = pages.some((p) =>
    (p.blocks || []).some((b) =>
      b.borderStyle === 'sppd'
      || /surat perintah perjalanan dinas|kantor yang dikunjungi|tempat kedudukan/i.test(JSON.stringify(b))
    )
  );
  const pageLines = pages.map((p, idx) => {
    const blocks = Array.isArray(p.blocks) ? p.blocks : [];
    const ids = blocks.map((b) => {
      if (b.type === 'table') return `${b.blockId} [tabel ${b.borderStyle || 'grid'}, ${b.rowCount || (b.rows || []).length} brs]`;
      return `${b.blockId} (${b.type})`;
    });
    return `- Halaman ${p.pageNumber || (idx + 1)}: ${ids.length > 0 ? ids.join(', ') : '(kosong)'}`;
  });
  return [
    `PERINGATAN DOKUMEN MULTI-HALAMAN (${pages.length} HALAMAN${hasSppdTable ? ' — PAKET SURAT TUGAS + SPPD' : ''}):`,
    ...pageLines,
    'WAJIB periksa dan perbarui SEMUA halaman di atas secara menyeluruh! Gunakan "replaceAll" untuk mengganti alamat/lokasi/nama kegiatan/instansi yang muncul berulang di seluruh halaman, serta sertakan patch "setTableCell" / "setParagraph" / "setSignature" untuk setiap sel SPPD & Keterangan di halaman 2 s.d. akhir yang terdampak. DILARANG hanya mengedit 1 blok di Halaman 1 saja!'
  ].join('\n');
}

/**
 * Memvalidasi apakah respons edit AI pada dokumen multi-halaman sudah cukup menyeluruh
 * (tidak berhenti secara malas pada 1 paragraf Halaman 1 saat user meminta update seluruh halaman / SPPD).
 */
export function validateMultiPageEditCompleteness(data = {}, {
  userMessage = '',
  activeDocumentSnapshot = null,
  hasAttachments = false
} = {}) {
  const pages = Array.isArray(activeDocumentSnapshot?.pages) ? activeDocumentSnapshot.pages : [];
  if (pages.length < 2) return { valid: true, errors: [] };

  const intent = String(data?.intent || '').trim().toLowerCase();
  const patches = Array.isArray(data?.editPlan?.patches)
    ? data.editPlan.patches
    : (Array.isArray(data?.patches) ? data.patches : []);
  if (intent !== 'edit_letter' && patches.length === 0) {
    return { valid: true, errors: [] };
  }
  if (patches.length === 0) {
    return { valid: true, errors: [] };
  }

  const msg = String(userMessage || '').toLowerCase();
  const isComprehensiveCue = /\b(seluruh\s+halaman|semua\s+halaman|tiap\s+halaman|setiap\s+halaman|semuanya|keseluruhan|sppd|surat\s+tugas|sesuaikan|samakan|sinkronkan|selaraskan|alamat|lokasi|tempat\s+tujuan|kantor\s+yang\s+dikunjungi)\b/i.test(msg)
    || (hasAttachments && /\b(sesuaikan|samakan|ubah|ganti|update|perbarui|revisi|ikut|berdasarkan|lampiran|surat\s+ini)\b/i.test(msg));

  if (!isComprehensiveCue) {
    return { valid: true, errors: [] };
  }

  const hasGlobalOp = patches.some((p) => {
    const op = String(p?.op || '').trim().toLowerCase();
    return op === 'replaceall'
      || op === 'findreplace'
      || op === 'replaceeverywhere'
      || op === 'globalreplace'
      || op === 'setpageformat'
      || op === 'deletepage'
      || op === 'cleardocument';
  });
  if (hasGlobalOp) {
    return { valid: true, errors: [] };
  }

  const touchedPages = new Set();
  for (const p of patches) {
    const m = String(p?.blockId || '').match(/^p(\d+)_/i);
    if (m) touchedPages.add(Number(m[1]));
  }

  if (touchedPages.size >= 2) {
    return { valid: true, errors: [] };
  }

  // Jika hanya menyentuh 1 halaman (khususnya hanya Halaman 1) dengan ≤ 2 patch pada permintaan lintas-halaman/SPPD
  if (patches.length <= 2 && (touchedPages.size === 0 || (touchedPages.size === 1 && touchedPages.has(0)))) {
    return {
      valid: false,
      errors: [
        `Dokumen terbuka terdiri dari ${pages.length} halaman (termasuk tabel di halaman 2 s.d. ${pages.length}), tetapi editPlan.patches Anda hanya mengubah ${patches.length} bagian di Halaman 1 saja! WAJIB audit seluruh halaman 1..${pages.length}, tambahkan op "replaceAll" untuk mengganti alamat/lokasi/kegiatan/instansi di semua halaman sekaligus, dan sertakan patch "setTableCell"/"setParagraph" pada halaman 2 s.d. ${pages.length} (termasuk SPPD Poin 4, 5, 6 & Tabel Keterangan I/II).`
      ]
    };
  }

  return { valid: true, errors: [] };
}

export function buildChatCopilotUserPrompt({
  userMessage = '',
  activeDocumentSnapshot = null,
  targetWorkspace = 'smart-canvas',
  schoolName = 'SMK IT Al-Hawari',
  principalName = 'Dian Nurhamdani, S.Pd.',
  schoolCode = '',
  unitId = '',
  npsn = '',
  address = '',
  tuName = '',
  dateStr = '',
  staffDirectory = DEFAULT_TEACHERS,
  references = [],
  matchMode = 'fresh',
  totalKnowledgeCount = 0,
  allowLayoutRestructure = false,
  attachmentsMeta = [],
  extractedAttachmentsContext = '',
  activeModeTab = '',
  hasFolder = false,
  executionMode = 'confirm'
} = {}) {
  const isSmp = unitId === 'smp' || /\bsmp\b/i.test(String(schoolName || schoolCode || ''));
  const resolvedSchoolCode = schoolCode || (isSmp ? 'SMPITA' : 'SMKITA');
  const resolvedPrincipal = principalName || (isSmp ? 'Yangyang Budiman, S.Pd.' : 'Dian Nurhamdani, S.Pd.');
  const staffSection = formatStaffDirectoryForPrompt({ staffDirectory, userMessage });
  const refSection = formatKnowledgeReferencesSection({
    references,
    matchMode,
    totalKnowledgeCount,
    modePurpose: 'percakapan & penyusunan/revisi surat'
  });

  const hasOpenDoc = Boolean(activeDocumentSnapshot && targetWorkspace !== 'none');
  const multiPageGuide = hasOpenDoc ? summarizeMultiPageSnapshotForPrompt(activeDocumentSnapshot) : '';
  const openDocSection = hasOpenDoc
    ? `${multiPageGuide ? `${multiPageGuide}\n\n` : ''}DOKUMEN TERBUKA SAAT INI (Editor: ${targetWorkspace === 'canvas' ? 'Lembar Kerja Standar' : 'Word Pro Multi-Halaman'}):\n${JSON.stringify(activeDocumentSnapshot, null, 2)}`
    : 'DOKUMEN TERBUKA SAAT INI: Kosong / Belum ada draf aktif.';

  const modeDirective = allowLayoutRestructure
    ? 'Status Kunci Tabel: RESTRUKTURISASI DIIZINKAN bila memang diminta eksplisit.'
    : 'Status Kunci Tabel: MODE BEDAH (SURGICAL) AKTIF — jaga struktur tabel & slot QR tetap utuh jika melakukan edit_letter.';

  const directApplyDirective = executionMode === 'direct_apply'
    ? '\nMODE EKSEKUSI LANGSUNG KE KANVAS AKTIF: Pengguna sedang bekerja langsung di dalam editor. Apabila pesan pengguna menginstruksikan membuat surat/dokumen baru, membuat ulang, menghapus bagian/halaman, menambah isi/jadwal/bagian, mengubah teks/identitas/data, atau mengatur format (meski detailnya singkat — lengkapi bagian standar secara wajar atau gunakan placeholder [..] yang rapi), WAJIB langsung kembalikan intent "create_letter" atau "edit_letter" beserta payload lengkap agar langsung diperbarui di kanvas tanpa bertanya konfirmasi penerapan! Gunakan intent "chat" apabila pengguna bertanya, berkonsultasi, atau meminta analisa/OCR/review dokumen. Untuk followUpQuestion pada create_letter/edit_letter, kosongkan saja atau beri saran penyempurnaan lanjutan yang singkat.'
    : (executionMode === 'consult'
        ? '\nMODE NGOBROL & RANCANG DULU AKTIF: Jawab secara konsultatif (intent: "chat"), cek kelengkapan data (unit SMP/SMK, nama, tanggal, tempat, keperluan), usulkan kerangka "letterOutline" serta "quickReplies" yang membantu sebelum menulis draf lengkap.'
        : (executionMode === 'smart_consult'
            ? '\nMODE CERDAS ADAPTIF AKTIF: Jika perintah surat masih kurang detail penting atau pengguna mengajak diskusi/analisa, tanya/klarifikasi/analisa dulu dengan "intent": "chat". Jika detail sudah cukup jelas atau pengguna menyuruh buat/edit/hapus/buat ulang, langsung kembalikan "intent": "create_letter" / "edit_letter".'
            : ''));

  const intentClassification = classifyUserPromptIntent(userMessage, {
    hasActiveDoc: hasOpenDoc,
    activeModeTab,
    hasAttachments: Array.isArray(attachmentsMeta) && attachmentsMeta.length > 0,
    attachmentCount: Array.isArray(attachmentsMeta) ? attachmentsMeta.length : 0,
    hasFolder
  });

  const attSection = Array.isArray(attachmentsMeta) && attachmentsMeta.length > 0
    ? `Lampiran Pengguna Saat Ini: ${attachmentsMeta.map(a => `${a.name || 'berkas'} (${a.mimeType || 'file'}${a.summaryLabel ? `, ${a.summaryLabel}` : ''})`).join(', ')}. Baca isi & hasil OCR lampiran ini dengan teliti.`
    : '';
  const extractedSection = String(extractedAttachmentsContext || '').trim();

  return `
PESAN PENGGUNA SAAT INI:
"${userMessage}"
${intentClassification.directiveText ? `\nKLASIFIKASI PERINTAH PENGGUNA: ${intentClassification.directiveText}` : ''}
${attSection ? `\n${attSection}` : ''}
${extractedSection ? `\nKONTEN EKSTRAKSI & OCR LAMPIRAN PENGGUNA:\n${extractedSection}` : ''}

KONTEKS SEKOLAH (UNIT TARGET TERDETEKSI: ${isSmp ? 'SMP' : 'SMK'}):
- targetUnit: "${isSmp ? 'smp' : 'smk'}"
- Nama Sekolah Resmi: ${schoolName || (isSmp ? 'SMP IT AL-HAWARI - CIBIUK' : 'SMK IT AL-HAWARI')}
- Kepala Sekolah (Penanda Tangan Wajib): ${resolvedPrincipal}
- Kode Penomoran Unit: ${resolvedSchoolCode} (gunakan format {prefix}/{urut}/{KODE_JENIS}.${resolvedSchoolCode}/{bulanRomawi}/{tahun})${npsn ? `\n- NPSN: ${npsn}` : ''}${address ? `\n- Alamat: ${address}` : ''}${tuName ? `\n- Kepala Tata Usaha (TU): ${tuName}` : ''}
- Tanggal Hari Ini: ${dateStr || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })}
- ${modeDirective}${directApplyDirective}

${staffSection}

${openDocSection}

${refSection}

Kembalikan JSON terstruktur sesuai skema CHAT_COPILOT_SYSTEM_PROMPT.
`.trim();
}

export function normalizeAiChatResponse(parsedJson, {
  userMessage = '',
  hasActiveDoc = false,
  allowLayoutRestructure = false,
  executionMode = 'confirm',
  targetUnitId = '',
  targetSchoolProfile = null,
  staffDirectory = DEFAULT_TEACHERS
} = {}) {
  const raw = (parsedJson && typeof parsedJson === 'object') ? parsedJson : {};
  let intent = String(raw.intent || '').trim().toLowerCase();

  let letterDraft = raw.letterDraft && typeof raw.letterDraft === 'object' ? raw.letterDraft : null;
  let editPlan = raw.editPlan && typeof raw.editPlan === 'object' ? raw.editPlan : null;

  // Backward-compatible fallback jika LLM mengembalikan payload flat (tanpa wrapper intent) atau salah melabeli 'chat' padahal menyertakan draf/patch
  if (!['chat', 'create_letter', 'edit_letter'].includes(intent) || (executionMode === 'direct_apply' && intent === 'chat' && (letterDraft || editPlan || Array.isArray(raw.patches) || Array.isArray(raw.blocks)))) {
    if (editPlan && (Array.isArray(editPlan.patches) || Array.isArray(editPlan.blocks))) {
      intent = 'edit_letter';
    } else if (letterDraft && (Array.isArray(letterDraft.blocks) || letterDraft.templatePreset || letterDraft.letterTitle)) {
      intent = 'create_letter';
    } else if (Array.isArray(raw.patches) && raw.patches.length > 0) {
      intent = 'edit_letter';
      editPlan = {
        editScope: raw.editScope || 'surgical',
        summaryOfChanges: raw.summaryOfChanges || raw.reply || 'Perbaikan surat siap diterapkan.',
        patches: raw.patches
      };
    } else if (Array.isArray(raw.blocks) && raw.blocks.length > 0) {
      if (hasActiveDoc && raw.editScope) {
        intent = 'edit_letter';
        editPlan = { ...raw };
      } else {
        intent = 'create_letter';
        letterDraft = { ...raw };
      }
    } else if (raw.templatePreset) {
      intent = 'create_letter';
      letterDraft = { ...raw };
    } else {
      intent = 'chat';
    }
  }

  if (intent === 'create_letter' && !letterDraft && (Array.isArray(raw.blocks) || raw.templatePreset)) {
    letterDraft = { ...raw };
  }
  if (intent === 'edit_letter' && !editPlan && (Array.isArray(raw.patches) || Array.isArray(raw.blocks))) {
    editPlan = { ...raw };
  }

  const intentCheck = classifyUserPromptIntent(userMessage, { hasActiveDoc });

  // Pada perintah "buat ulang" / "rombak total", jangan terjebak di edit_letter jika LLM mengirim blocks penuh
  if (intentCheck.isRecreate && intent === 'edit_letter' && editPlan && !letterDraft && Array.isArray(editPlan.blocks) && editPlan.blocks.length > 0) {
    intent = 'create_letter';
    letterDraft = { ...editPlan };
    editPlan = null;
  }

  // Jika pengguna murni meminta ANALISA/OCR saja (bukan analisa+laporan), pastikan intent tetap "chat"
  if (intentCheck.isAnalyze && !intentCheck.isAnalyzeAndReport && (intent === 'create_letter' || intent === 'edit_letter') && !/\b(buat|edit|ubah|hapus)\b/i.test(String(userMessage || ''))) {
    intent = 'chat';
  }

  // Pada kanvas kosong di mode eksekusi langsung, editPlan penuh otomatis dipromosikan menjadi create_letter
  if (executionMode === 'direct_apply' && !hasActiveDoc && intent === 'edit_letter' && editPlan && !letterDraft && Array.isArray(editPlan.blocks) && editPlan.blocks.length > 0) {
    intent = 'create_letter';
    letterDraft = { ...editPlan };
    editPlan = null;
  }

  if (intent === 'create_letter' && letterDraft) {
    const inferredLongDoc = intentCheck.isLongDocument
      || String(letterDraft.documentKind || '').toLowerCase() === 'long_document'
      || Boolean(letterDraft.hideKop)
      || (Array.isArray(letterDraft.blocks) && (
        letterDraft.blocks.length >= 10
        || letterDraft.blocks.some((b) => String(b?.type || '').toLowerCase() === 'pagebreak')
      ));
    if (inferredLongDoc && !letterDraft.documentKind) {
      letterDraft = { ...letterDraft, documentKind: 'long_document' };
    }
  }

  // Paksa mode surgical pada editPlan bila user tidak meminta rombak tata letak
  const allowRestructure = allowLayoutRestructure || shouldAllowLayoutRestructure(userMessage);
  if (intent === 'edit_letter' && editPlan && Array.isArray(editPlan.patches) && editPlan.patches.length > 0 && !allowRestructure) {
    editPlan = { ...editPlan, editScope: 'surgical' };
  }

  if (intent === 'create_letter' && !letterDraft) {
    intent = 'chat';
  }
  if (intent === 'edit_letter' && !editPlan) {
    intent = 'chat';
  }

  // Selaraskan targetUnit & penandatangan Kepala Sekolah otomatis bila ada konteks target unit SMP/SMK
  const resolvedUnit = targetUnitId || targetSchoolProfile?.unitId
    || (letterDraft?.targetUnit && /^(smp|smk)$/i.test(String(letterDraft.targetUnit)) ? String(letterDraft.targetUnit).toLowerCase() : '');
  if (intent === 'create_letter' && letterDraft && resolvedUnit) {
    const defaultPrincipal = resolvedUnit === 'smp' ? 'Yangyang Budiman, S.Pd.' : 'Dian Nurhamdani, S.Pd.';
    const expectedPrincipal = targetSchoolProfile?.principalName || defaultPrincipal;
    const expectedCode = targetSchoolProfile?.schoolCode || (resolvedUnit === 'smp' ? 'SMPITA' : 'SMKITA');
    const prevSig = (letterDraft.signer && typeof letterDraft.signer === 'object') ? letterDraft.signer : {};
    const sigTitle = String(prevSig.title || '').trim();
    const isExplicitTu = /\btata\s*usaha\b|\bktu\b|\btu\b/i.test(sigTitle) && !/kepala\s*sekolah/i.test(sigTitle);
    const sigNameStr = String(prevSig.name || '').trim();
    const mentionsOtherKepsek = resolvedUnit === 'smp'
      ? /dian\s+nurh/i.test(sigNameStr)
      : /yangyang\s+budiman/i.test(sigNameStr);
    const fixedNomor = letterDraft.nomorSurat
      ? String(letterDraft.nomorSurat).replace(/\b(SMKITA|SMPITA)\b/gi, expectedCode)
      : letterDraft.nomorSurat;

    letterDraft = {
      ...letterDraft,
      targetUnit: resolvedUnit,
      ...(fixedNomor ? { nomorSurat: fixedNomor } : {}),
      signer: {
        ...prevSig,
        city: prevSig.city || targetSchoolProfile?.city || 'Garut',
        date: prevSig.date || letterDraft.tanggalSurat || '',
        title: isExplicitTu ? (targetSchoolProfile?.tuTitle || sigTitle) : (prevSig.title || targetSchoolProfile?.principalTitle || 'Kepala Sekolah'),
        name: isExplicitTu
          ? (prevSig.name || targetSchoolProfile?.tuName || expectedPrincipal)
          : ((!sigNameStr || mentionsOtherKepsek || /kepala\s*sekolah/i.test(sigTitle || 'Kepala Sekolah')) ? expectedPrincipal : sigNameStr),
        nip: prevSig.nip || targetSchoolProfile?.principalNip || '-'
      }
    };
  }

  const checklist = Array.isArray(raw.checklist)
    ? raw.checklist.map(x => String(x || '').trim()).filter(Boolean).slice(0, 6)
    : [];

  const quickReplies = Array.isArray(raw.quickReplies)
    ? [...new Set(raw.quickReplies.map(x => String(x || '').trim()).filter(Boolean))].slice(0, 5)
    : [];

  let letterOutline = null;
  if (raw.letterOutline && typeof raw.letterOutline === 'object') {
    const o = raw.letterOutline;
    const mainPoints = Array.isArray(o.mainPoints) ? o.mainPoints.map(x => String(x || '').trim()).filter(Boolean).slice(0, 8) : [];
    const missingDetails = Array.isArray(o.missingDetails) ? o.missingDetails.map(x => String(x || '').trim()).filter(Boolean).slice(0, 6) : [];
    if (o.letterTitle || mainPoints.length > 0 || missingDetails.length > 0) {
      letterOutline = {
        letterTitle: String(o.letterTitle || 'RENCANA SURAT').trim(),
        kodeJenisSurat: String(o.kodeJenisSurat || '').trim(),
        targetUnit: String(o.targetUnit || resolvedUnit || '').toLowerCase(),
        tujuan: String(o.tujuan || '').trim(),
        mainPoints,
        missingDetails
      };
    }
  }

  // Dalam mode 'consult' murni, jangan langsung terapkan draft kecuali pengguna eksplisit menyuruh buatkan sekarang
  if (executionMode === 'consult' && intent !== 'chat' && !isExplicitDraftNowCommand(userMessage)) {
    if (intent === 'create_letter' && letterDraft && !letterOutline) {
      letterOutline = {
        letterTitle: String(letterDraft.letterTitle || letterDraft.title || 'RENCANA SURAT').trim(),
        kodeJenisSurat: String(letterDraft.kodeJenisSurat || '').trim(),
        targetUnit: String(letterDraft.targetUnit || resolvedUnit || '').toLowerCase(),
        tujuan: String(letterDraft.tujuan || '').trim(),
        mainPoints: (letterDraft.blocks || [])
          .filter(b => b && (b.text || b.runs))
          .map(b => String(b.text || b.runs?.map(r => r.text).join('') || '').trim())
          .filter(Boolean)
          .slice(0, 4),
        missingDetails: []
      };
    }
    intent = 'chat';
    letterDraft = null;
    editPlan = null;
  }

  let reply = String(raw.reply || raw.message || raw.answer || raw.summaryOfChanges || '').trim();
  if (!reply) {
    if (intent === 'create_letter') {
      reply = `Baik, saya telah menyusun draf "${letterDraft.letterTitle || letterDraft.title || 'Surat Resmi Sekolah'}" sesuai kebutuhan Anda.`;
    } else if (intent === 'edit_letter') {
      reply = editPlan.summaryOfChanges || 'Baik, saya sudah menyiapkan rancangan perbaikan dokumen dengan tetap menjaga struktur dan tabel yang rapi.';
    } else {
      reply = 'Baik, ada hal lain pada surat ini yang ingin Anda diskusikan atau sesuaikan?';
    }
  }

  let followUpQuestion = String(raw.followUpQuestion || '').trim();
  if (executionMode === 'direct_apply' && (intent === 'create_letter' || intent === 'edit_letter')) {
    if (/apakah (anda|bapak\/ibu) ingin.*(menerapkan|terapkan|perbaikannya pada editor|ke editor)/i.test(followUpQuestion)) {
      followUpQuestion = '';
    }
  } else if (!followUpQuestion) {
    if (intent === 'create_letter') {
      followUpQuestion = 'Apakah Anda ingin langsung menerapkan draf surat ini ke editor sekarang?';
    } else if (intent === 'edit_letter') {
      followUpQuestion = 'Apakah Anda ingin saya langsung menerapkan perbaikannya pada editor?';
    }
  }

  return applyStaffMatchesToAiResult({
    intent,
    reply,
    checklist,
    followUpQuestion,
    quickReplies,
    letterOutline,
    letterDraft,
    editPlan
  }, {
    userMessage,
    staffDirectory: targetSchoolProfile?.staffDirectory || staffDirectory
  });
}
