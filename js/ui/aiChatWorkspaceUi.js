/**
 * aiChatWorkspaceUi.js - Helper UI, Markdown Renderer, & Preferensi Layout Khusus Halaman AI Asisten
 * Terisolasi khusus untuk mode Full Workspace AI Asisten agar tidak memengaruhi halaman lain.
 */

const AIWS_PREFS_STORAGE_KEY = 'alhawari_aichat_ui_prefs_v1';

const DEFAULT_AIWS_PREFS = Object.freeze({
  sidebarCollapsed: false,
  rightPanelOpen: false,
  widthMode: 'normal', // 'normal' | 'wide'
  focusMode: false
});

/**
 * Memuat preferensi layout lokal khusus halaman AI Asisten dari localStorage.
 */
export function loadAiWorkspaceUiPrefs() {
  if (typeof localStorage === 'undefined') return { ...DEFAULT_AIWS_PREFS };
  try {
    const raw = localStorage.getItem(AIWS_PREFS_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_AIWS_PREFS };
    const parsed = JSON.parse(raw);
    return {
      sidebarCollapsed: Boolean(parsed?.sidebarCollapsed),
      rightPanelOpen: Boolean(parsed?.rightPanelOpen),
      widthMode: parsed?.widthMode === 'wide' ? 'wide' : 'normal',
      focusMode: Boolean(parsed?.focusMode)
    };
  } catch {
    return { ...DEFAULT_AIWS_PREFS };
  }
}

/**
 * Menyimpan preferensi layout lokal halaman AI Asisten ke localStorage.
 */
export function saveAiWorkspaceUiPrefs(prefs = {}) {
  const next = {
    sidebarCollapsed: Boolean(prefs.sidebarCollapsed),
    rightPanelOpen: Boolean(prefs.rightPanelOpen),
    widthMode: prefs.widthMode === 'wide' ? 'wide' : 'normal',
    focusMode: Boolean(prefs.focusMode)
  };
  if (typeof localStorage !== 'undefined') {
    try {
      localStorage.setItem(AIWS_PREFS_STORAGE_KEY, JSON.stringify(next));
    } catch {}
  }
  return next;
}

function escapeHtmlSafe(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function sanitizeSafeExternalUrl(raw = '') {
  const trimmed = String(raw || '').trim();
  if (/^https?:\/\//i.test(trimmed)) return trimmed;
  return '';
}

function formatInlineMarkdown(escapedLine = '') {
  const placeholders = [];
  const stash = (html) => {
    const token = `\u0000MD${placeholders.length}\u0000`;
    placeholders.push(html);
    return token;
  };

  // 1. Inline code first so formatting inside code spans is preserved verbatim
  let out = escapedLine.replace(/`([^`\n]+)`/g, (_, code) => stash(`<code>${code}</code>`));

  // 2. Markdown links [label](https://...)
  out = out.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/gi, (_, label, url) => {
    const safeUrl = sanitizeSafeExternalUrl(url);
    if (!safeUrl) return `${label} (${url})`;
    return stash(`<a href="${safeUrl}" target="_blank" rel="noopener noreferrer">${label}</a>`);
  });

  // 3. Bold, italic, strikethrough
  out = out
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/__(.+?)__/g, '<strong>$1</strong>')
    .replace(/(^|[^*\w])\*([^*\n]+)\*(?!\*)/g, '$1<em>$2</em>')
    .replace(/~~(.+?)~~/g, '<del>$1</del>');

  // 4. Restore stashed spans
  return out.replace(/\u0000MD(\d+)\u0000/g, (_, idx) => placeholders[Number(idx)] || '');
}

function parseTableCells(line = '') {
  let trimmed = String(line || '').trim();
  if (trimmed.startsWith('|')) trimmed = trimmed.slice(1);
  if (trimmed.endsWith('|')) trimmed = trimmed.slice(0, -1);
  return trimmed.split('|').map(c => c.trim());
}

function isTableSeparatorLine(line = '') {
  const t = String(line || '').trim();
  return /^\|?(\s*:?-{2,}:?\s*\|)+\s*:?-{2,}:?\s*\|?$/.test(t)
    || /^\|?\s*:?-{2,}:?\s*\|?$/.test(t);
}

/**
 * Merender Markdown respons AI (Heading, Paragraf, List, Tabel dengan horizontal scroll,
 * Code block dengan tombol salin, Blockquote, dan Link) secara aman dari XSS.
 */
export function renderRichMarkdownHtml(rawText = '') {
  const normalized = String(rawText ?? '').replace(/\r\n?/g, '\n');
  if (!normalized.trim()) return '';

  // Ekstrak fenced code blocks lebih dulu
  const codeBlocks = [];
  const withPlaceholders = normalized.replace(/```([a-zA-Z0-9_+-]*)\n?([\s\S]*?)```/g, (_, lang, code) => {
    const idx = codeBlocks.length;
    const cleanLang = escapeHtmlSafe(lang || 'teks');
    const cleanCode = escapeHtmlSafe(String(code || '').replace(/\n$/, ''));
    codeBlocks.push(
      `<div class="aiws-code-wrap"><div class="aiws-code-head"><span>${cleanLang}</span><button type="button" class="aiws-copy-code-btn" data-copy-code="1">Salin kode</button></div><pre><code>${cleanCode}</code></pre></div>`
    );
    return `\n\u0000CODEBLOCK_${idx}\u0000\n`;
  });

  const lines = withPlaceholders.split('\n');
  const htmlBlocks = [];
  let i = 0;

  while (i < lines.length) {
    const rawLine = lines[i];
    const trimmed = rawLine.trim();

    if (!trimmed) {
      i += 1;
      continue;
    }

    const codeMatch = trimmed.match(/^\u0000CODEBLOCK_(\d+)\u0000$/);
    if (codeMatch) {
      htmlBlocks.push(codeBlocks[Number(codeMatch[1])] || '');
      i += 1;
      continue;
    }

    // Horizontal rule
    if (/^(-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      htmlBlocks.push('<hr class="aiws-md-hr">');
      i += 1;
      continue;
    }

    // Heading (# .. ####)
    const headingMatch = trimmed.match(/^(#{1,4})\s+(.+)$/);
    if (headingMatch) {
      const level = Math.min(4, Math.max(1, headingMatch[1].length));
      const tag = `h${Math.min(4, level + 1)}`; // h2..h5 inside message body
      htmlBlocks.push(`<${tag} class="aiws-md-h aiws-md-h${level}">${formatInlineMarkdown(escapeHtmlSafe(headingMatch[2]))}</${tag}>`);
      i += 1;
      continue;
    }

    // Blockquote (> ...)
    if (/^>\s?/.test(trimmed)) {
      const quoteLines = [];
      while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
        quoteLines.push(formatInlineMarkdown(escapeHtmlSafe(lines[i].trim().replace(/^>\s?/, ''))));
        i += 1;
      }
      htmlBlocks.push(`<blockquote class="aiws-md-quote">${quoteLines.join('<br>')}</blockquote>`);
      continue;
    }

    // GFM Pipe Table
    if (
      trimmed.includes('|')
      && i + 1 < lines.length
      && lines[i + 1].trim().includes('|')
      && isTableSeparatorLine(lines[i + 1])
    ) {
      const headers = parseTableCells(rawLine);
      i += 2;
      const bodyRows = [];
      while (i < lines.length && lines[i].trim().includes('|') && !lines[i].trim().startsWith('\u0000CODEBLOCK_')) {
        bodyRows.push(parseTableCells(lines[i]));
        i += 1;
      }
      const theadHtml = `<thead><tr>${headers.map(h => `<th>${formatInlineMarkdown(escapeHtmlSafe(h))}</th>`).join('')}</tr></thead>`;
      const tbodyHtml = bodyRows.length > 0
        ? `<tbody>${bodyRows.map(r => `<tr>${headers.map((_, colIdx) => `<td>${formatInlineMarkdown(escapeHtmlSafe(r[colIdx] ?? ''))}</td>`).join('')}</tr>`).join('')}</tbody>`
        : '';
      htmlBlocks.push(`<div class="aiws-table-scroll"><table class="aiws-md-table">${theadHtml}${tbodyHtml}</table></div>`);
      continue;
    }

    // Unordered list (- , * , + )
    if (/^[-*+]\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^[-*+]\s+/.test(lines[i].trim())) {
        const content = lines[i].trim().replace(/^[-*+]\s+/, '');
        items.push(`<li>${formatInlineMarkdown(escapeHtmlSafe(content))}</li>`);
        i += 1;
      }
      htmlBlocks.push(`<ul class="aiws-md-list">${items.join('')}</ul>`);
      continue;
    }

    // Ordered list (1. , 2. )
    if (/^\d+[.)]\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^\d+[.)]\s+/.test(lines[i].trim())) {
        const content = lines[i].trim().replace(/^\d+[.)]\s+/, '');
        items.push(`<li>${formatInlineMarkdown(escapeHtmlSafe(content))}</li>`);
        i += 1;
      }
      htmlBlocks.push(`<ol class="aiws-md-list is-ordered">${items.join('')}</ol>`);
      continue;
    }

    // Regular paragraph (group contiguous plain lines until blank or next block element)
    const pLines = [];
    while (i < lines.length) {
      const cur = lines[i];
      const curTrim = cur.trim();
      if (
        !curTrim
        || /^\u0000CODEBLOCK_\d+\u0000$/.test(curTrim)
        || /^#{1,4}\s+/.test(curTrim)
        || /^>\s?/.test(curTrim)
        || /^[-*+]\s+/.test(curTrim)
        || /^\d+[.)]\s+/.test(curTrim)
        || /^(-{3,}|\*{3,}|_{3,})$/.test(curTrim)
        || (curTrim.includes('|') && i + 1 < lines.length && isTableSeparatorLine(lines[i + 1]))
      ) {
        break;
      }
      pLines.push(formatInlineMarkdown(escapeHtmlSafe(curTrim)));
      i += 1;
    }
    if (pLines.length > 0) {
      htmlBlocks.push(`<p class="aiws-md-p">${pLines.join('<br>')}</p>`);
    }
  }

  return htmlBlocks.join('');
}

/**
 * Daftar Aksi Cepat profesional untuk Panel Kanan & Bottom Sheet Mobile AI Asisten.
 * Terhubung ke alur prompt & aksi asli sistem (tidak ada aksi fiktif).
 */
export const AIWS_RIGHT_QUICK_ACTIONS = Object.freeze([
  {
    id: 'new_letter',
    label: 'Buat Surat Baru',
    icon: 'filePlus',
    mode: 'fill',
    prompt: 'Buatkan surat dinas sekolah resmi SMP/SMK IT Al-Hawari dengan kop, nomor surat otomatis, dan struktur lengkap untuk: '
  },
  {
    id: 'revise_doc',
    label: 'Ubah / Revisi Dokumen',
    icon: 'edit',
    mode: 'fill',
    prompt: 'Tolong ubah dan revisi dokumen Word Pro aktif pada bagian berikut tanpa merusak struktur lainnya: '
  },
  {
    id: 'summarize',
    label: 'Ringkas Isi Dokumen',
    icon: 'summary',
    mode: 'send_consult',
    prompt: 'Buat ringkasan eksekutif poin-poin penting dari dokumen atau lampiran aktif beserta saran tindak lanjutnya.'
  },
  {
    id: 'puebi',
    label: 'Perbaiki Ejaan (PUEBI)',
    icon: 'spellcheck',
    mode: 'send_consult',
    prompt: 'Periksa ejaan PUEBI, tanda baca, dan tata bahasa kedinasan pada dokumen aktif serta daftar bagian yang perlu diperbaiki.'
  },
  {
    id: 'formalize',
    label: 'Ubah ke Format Resmi',
    icon: 'alignJustify',
    mode: 'send',
    prompt: 'Rapikan bahasa dan struktur dokumen aktif menjadi format surat dinas resmi sesuai tata naskah dinas sekolah.'
  },
  {
    id: 'analyze_folder',
    label: 'Analisa Folder → Laporan',
    icon: 'vault',
    mode: 'send_consult',
    prompt: 'Analisa seluruh berkas atau folder terlampir secara menyeluruh lalu buatkan laporan dokumen lengkap dengan tabel ringkasan dan rekomendasi tindak lanjut.'
  },
  {
    id: 'mail_merge',
    label: 'Mail Merge (Data Excel)',
    icon: 'spreadsheet',
    mode: 'nav_mail_merge',
    prompt: ''
  }
]);
