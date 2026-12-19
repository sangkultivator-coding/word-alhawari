/**
 * aboutView.js - Halaman About, Panduan Penggunaan Lengkap, Shortcut Keyboard & Pemecahan Masalah
 * Membantu operator TU, guru, maupun Kepala Sekolah memahami alur kerja setiap modul AI DocBuilder
 * serta menemukan solusi cepat saat menghadapi kendala (dilengkapi pencarian cerdas typo-tolerant).
 */

import { uiIcon } from './icons.js';
import { smartSearchAndRank } from '../utils/smartSearch.js';

export const WORD_PRO_SHORTCUT_LIST = Object.freeze([
  { group: 'Dokumen & Berkas', keys: 'Ctrl + N / Alt + N', action: 'Buat Dokumen Baru', desc: 'Membuka konfirmasi aman sebelum membersihkan kertas ke dokumen baru (di browser biasa, gunakan Alt + N agar tidak membuka jendela Chrome baru).' },
  { group: 'Dokumen & Berkas', keys: 'Ctrl + S', action: 'Simpan ke Gudang Surat', desc: 'Menyimpan perubahan ke draf Gudang Surat aktif tanpa membuat salinan ganda.' },
  { group: 'Dokumen & Berkas', keys: 'Ctrl + Shift + S / F12', action: 'Save As (Salinan Baru)', desc: 'Menyimpan dokumen sebagai arsip template terpisah di Gudang Surat.' },
  { group: 'Dokumen & Berkas', keys: 'Ctrl + O / Alt + O', action: 'Buka Gudang Surat', desc: 'Berpindah langsung ke daftar template & draf di Gudang Surat.' },
  { group: 'Dokumen & Berkas', keys: 'Ctrl + P', action: 'Cetak / Pratinjau PDF', desc: 'Membuka dialog cetak dan ekspor PDF vektor 1:1 presisi.' },
  { group: 'Dokumen & Berkas', keys: 'Ctrl + Shift + E', action: 'Sahkan / Update Surat Keluar', desc: 'Membuka modal pengesahan Barcode QR, catat Surat Keluar, atau Update Surat Keluar bila masih terbuka.' },
  { group: 'Dokumen & Berkas', keys: 'Ctrl + Enter', action: 'Tambah Halaman (Page Break)', desc: 'Menambahkan jeda halaman baru di posisi kursor aktif.' },

  { group: 'Navigasi, Cari & Zoom', keys: 'Cubit 2 Jari / Ctrl + Scroll', action: 'Cubit Zoom In / Out Kanvas', desc: 'Cubit layar sentuh/trackpad atau tahan Ctrl sambil gulir mouse di area kertas untuk memperbesar/memperkecil dokumen.' },
  { group: 'Navigasi, Cari & Zoom', keys: 'Ctrl + = / Ctrl + - / Ctrl + 0', action: 'Zoom In / Out / Reset 100%', desc: 'Mengatur skala tampilan kertas kanvas (+10%, -10%, atau kembali ke 100%).' },
  { group: 'Navigasi, Cari & Zoom', keys: 'Ctrl + F / Ctrl + H', action: 'Cari / Cari & Ganti Teks', desc: 'Membuka bilah pencarian & penggantian teks cepat lintas halaman Word Pro.' },
  { group: 'Navigasi, Cari & Zoom', keys: 'Alt + K', action: 'Tampil / Sembunyi Kop Surat', desc: 'Menghidupkan atau mematikan tampilan Kop Surat sekolah secara instan.' },
  { group: 'Navigasi, Cari & Zoom', keys: 'Ctrl + Shift + F', action: 'Mode Fokus Kanvas', desc: 'Menyembunyikan panel navigasi dan ribbon agar area mengetik lebih luas.' },
  { group: 'Navigasi, Cari & Zoom', keys: 'F1 / Ctrl + /', action: 'Buka Halaman About & Panduan', desc: 'Membuka halaman panduan lengkap dan daftar shortcut ini dari mana saja di kanvas.' },

  { group: 'Pemformatan Teks Word', keys: 'Ctrl + Z / Ctrl + Y', action: 'Urungkan (Undo) / Ulangi (Redo)', desc: 'Membatalkan atau mengulangi langkah pengetikan serta perubahan tata letak.' },
  { group: 'Pemformatan Teks Word', keys: 'Ctrl + B / Ctrl + I / Ctrl + U', action: 'Tebal / Miring / Garis Bawah', desc: 'Mengaktifkan atau menonaktifkan format huruf tebal, miring, atau bergaris bawah.' },
  { group: 'Pemformatan Teks Word', keys: 'Ctrl + L / E / R / J', action: 'Rata Kiri / Tengah / Kanan / Justify', desc: 'Mengatur perataan paragraf aktif persis seperti Microsoft Word.' },
  { group: 'Pemformatan Teks Word', keys: 'Ctrl + Shift + L / 8', action: 'Daftar Poin (Bullet List)', desc: 'Mengubah paragraf menjadi daftar bertanda titik/bullet.' },
  { group: 'Pemformatan Teks Word', keys: 'Ctrl + Shift + 7', action: 'Daftar Bernomor (1, 2, 3)', desc: 'Mengubah paragraf menjadi daftar bernomor otomatis.' },
  { group: 'Pemformatan Teks Word', keys: 'Ctrl + ] / Ctrl + [', action: 'Perbesar / Perkecil Huruf', desc: 'Menaikkan atau menurunkan ukuran teks yang sedang dipilih.' },
  { group: 'Pemformatan Teks Word', keys: 'Ctrl + Alt + 1 / 2 / 3 / 0', action: 'Judul 1 / 2 / 3 / Teks Normal', desc: 'Menerapkan gaya heading dokumen atau mengembalikan ke paragraf normal.' },
  { group: 'Pemformatan Teks Word', keys: 'Ctrl + \\', action: 'Bersihkan Format Teks', desc: 'Menghapus warna/ukuran/gaya tempelan yang berantakan kembali ke standar dokumen.' }
]);

export const ABOUT_GUIDE_SECTIONS = Object.freeze([
  {
    id: 'word-pro',
    category: 'word-pro',
    tab: 'smart-canvas',
    badge: 'Editor Utama',
    title: 'Word Pro — Editor Surat Multi-Halaman & Cubit Zoom',
    summary: 'Kanvas penulisan dokumen resmi sekolah (A4 / F4 / Letter / Legal) dengan Kop otomatis SMP & SMK IT Al-Hawari, penggaris margin CM, penomoran halaman Romawi/Angka, tabel SPPD, dan AI Copilot terintegrasi.',
    steps: [
      'Pilih unit sekolah (SMK / SMP) di kanan atas ribbon untuk menyelaraskan Kop Surat, NPSN, kode penomoran, dan tanda tangan Kepala Sekolah.',
      'Gunakan 2 jari di layar sentuh/trackpad (Cubit Zoom) atau tahan Ctrl + Scroll Mouse pada area kertas untuk Zoom In/Out halus hingga 200%, atau pakai Ctrl + = / Ctrl + - / Ctrl + 0.',
      'Klik menu Tab Sisipkan untuk menyisipkan Tabel Grid, Rincian Identitas (Nama/NIS), 2 Kolom, Gambar, Header/Footer, atau Template 3 Halaman (Surat Tugas + SPPD + Keterangan).',
      'Jika sedang mengetik dari awal dan ingin kertas bersih baru, tekan Ctrl + N (atau Alt + N di tab browser) — sistem menanyakan apakah isi lama perlu disimpan dulu.'
    ]
  },
  {
    id: 'outgoing-qr',
    category: 'outgoing',
    tab: 'outgoing',
    badge: 'Pengesahan & QR',
    title: 'Alur Pengesahan QR, Update Surat Keluar, & Atur Posisi TTD',
    summary: 'Sistem memisahkan draf sah di kanvas dengan arsip permanen Surat Keluar. Isi teks Surat Keluar terkunci demi keaslian nomor, namun tata letak dan ruang TTD tetap bisa dirapikan.',
    steps: [
      'Tahap 1 (Opsional — Terbitkan QR Dulu): Klik "Sahkan Dokumen" -> "Terbitkan QR Dulu". Barcode QR sudah langsung berstatus SAH & terbaca di portal verifikasi (?v=...) tanpa mengunci dokumen ke Surat Keluar.',
      'Setelah dirapikan di kanvas Word Pro, Anda bisa klik "Simpan ke Gudang Surat" sebagai arsip/template siap pakai, atau klik "Kunci & Simpan ke Surat Keluar".',
      'Update Surat Keluar dari Word Pro: Jika Anda sudah klik "Sahkan QR & Simpan Surat Keluar" dan dokumennya MASIH TERBUKA di Word Pro, tombol berubah menjadi "Update Surat Keluar". Anda bebas memperbaiki isi/letak QR lalu memperbarui arsip yang sama tanpa membuat nomor urut baru.',
      'Merapikan QR Sempit di Halaman Surat Keluar: Buka "Lihat" -> "Atur Posisi QR". Klik "Auto-Ruang TTD" (otomatis memperlebar jarak tanda tangan), pilih ukuran 60px jika kolom sempit, atau aktifkan "Atur Posisi Teks" (Anti-Ubah Isi) untuk menggeser paragraf/nama pejabat tanpa mengubah satu huruf pun.'
    ]
  },
  {
    id: 'ai-copilot',
    category: 'ai',
    tab: 'ai-chat',
    badge: 'Kecerdasan Buatan',
    title: 'AI Asisten, Copilot Word Pro, OCR Dokumen, & Gudang API',
    summary: 'Mendukung pembuatan surat pendek hingga laporan/proposal panjang multi-halaman, edit bedah (surgical edit) tanpa merusak kop/tabel, serta analisis lampiran PDF, Word, Excel, PowerPoint, & gambar.',
    steps: [
      'Gunakan Panel AI Copilot di kanan Word Pro jika ingin langsung menyisipkan atau merevisi dokumen yang sedang terbuka di kanvas tanpa berpindah tab.',
      'Gunakan tab AI Asisten penuh untuk diskusi multi-topik, riwayat chat (Pin, Arsip, Pencarian), serta analisis beberapa lampiran dokumen sekaligus.',
      'Pilih mode interaksi: Mode Cerdas (konsultasi + eksekusi), Mode Konsultasi (rencana dulu), atau Terapkan Langsung ke Word Pro.',
      'Tambahkan beberapa kunci API (Groq, Gemini, OpenAI, DeepSeek) di menu Gudang API agar sistem melakukan rotasi otomatis saat salah satu kuota habis.'
    ]
  },
  {
    id: 'mail-merge',
    category: 'mail-merge',
    tab: 'mail-merge',
    badge: 'Surat Massal',
    title: 'Mail Merge Multi-Sheet Excel & Database Live SIMDIK',
    summary: 'Buat puluhan hingga ratusan surat personal (Surat Keterangan Siswa Aktif, Undangan Rapat, Keterangan PIP) sekaligus dalam 1 klik dengan nomor urut otomatis & PDF/ZIP per nama.',
    steps: [
      'Ambil template dari Gudang Surat atau Word Pro, atau unggah file Excel (.xlsx/.csv) — sistem otomatis mendeteksi semua Sheet sehingga Anda bisa memilih & meninjau isi setiap Sheet terlebih dahulu.',
      'Atau tarik data langsung dari SIMDIK (Data Siswa per rombel / Guru aktif) tanpa perlu menginput Excel manual.',
      'Cocokkan variabel seperti {{nama}}, {{nis}}, {{kelas}}, atau {{nomor_surat}} lewat Panel Pemetaan Field / Auto Map.',
      'Setelah disahkan, Anda bisa mengunduh 1 PDF Gabungan (Kop tampil konsisten di tiap halaman) maupun ZIP berisi PDF satuan per nama penerima beserta QR verifikasi masing-masing.'
    ]
  },
  {
    id: 'vaults-drive',
    category: 'vaults',
    tab: 'doc-vault',
    badge: 'Arsip & Google Drive',
    title: 'Gudang Surat, Gudang File Massal, Surat Masuk & Buku Agenda',
    summary: 'Memisahkan template surat siap edit (Gudang Surat), arsip surat resmi terkunci (Surat Keluar), surat masuk kamera/PDF, serta penyimpanan file non-surat bebas ukuran di Gudang File.',
    steps: [
      'Gudang Surat: Menyimpan template/draf format 1:1 lengkap dengan pratinjau kartu mini. Tandai bintang "Master Terkunci" agar menjadi rujukan utama gaya penulisan AI Copilot.',
      'Gudang File (Non-Persuratan): Unggah massal PDF, Word, Excel, PowerPoint, Foto kamera langsung, Video, & ZIP tanpa batas ukuran. Tersedia kompresi otomatis/manual, Auto-Rename sesuai jenis, Auto-Organize folder, serta fitur Scan & Rapikan Anomali Folder di Google Drive.',
      'Surat Masuk: Foto surat fisik langsung dari kamera HP atau unggah PDF, otomatis terindeks kode SM-001 dst. dan tersinkron ke Google Drive.',
      'Semua kolom pencarian di Gudang Surat, Gudang File, Surat Masuk, Surat Keluar, Antrean ACC, Mail Merge, AI Asisten, dan Beranda Mobile menggunakan pencarian cerdas toleran typo.'
    ]
  },
  {
    id: 'analytics',
    category: 'analytics',
    tab: 'analytics',
    badge: 'Analitik & Laporan',
    title: 'Dashboard Statistik, Analitik & Laporan Rekapitulasi Otomatis',
    summary: 'Memantau volume Surat Masuk & Surat Keluar per bulan, kecepatan persetujuan ACC Kepala Sekolah, distribusi kode klasifikasi surat, hingga menyusun laporan resmi otomatis.',
    steps: [
      'Filter dashboard secara langsung menurut Unit (SMP / SMK / Gabungan), Bulan, atau Tahun untuk melihat KPI aktual dan grafik tren 12 bulan.',
      'Klik langsung batang bulan pada grafik tren untuk memfokuskan metrik pada bulan tersebut; klik ulang untuk kembali ke semua bulan.',
      'Pantau bagian Antrean ACC Menunggu Terlama agar surat tertunda cepat ditinjau Kepala Sekolah.',
      'Pada bagian Generator Laporan Resmi, opsional klik "Perkaya Narasi dengan AI", lalu pilih "Buat & Buka di Word Pro", "Unduh Word (.docx)", "Cetak / PDF Laporan", atau "Ekspor Excel (.csv)".'
    ]
  },
  {
    id: 'student-cases',
    category: 'student-cases',
    tab: 'about',
    badge: 'Portal Kasus & BK',
    title: 'Halaman Khusus Pencatatan Kasus Siswa & Wali Kelas',
    summary: 'Ruang kerja terpisah dari editor Word (diakses lewat tombol "Kasus Siswa" di kanan atas atau ?app=kasus) untuk mencatat kronologi kasus tingkat Ringan/Sedang/Berat tanpa poin, laporan bulanan Wali Kelas, dan pembuatan surat sesuai ketentuan Kepala Sekolah/Kesiswaan.',
    steps: [
      'Klik tombol "Kasus Siswa" di kanan atas header (atau dari Beranda Mobile / Menu) untuk berpindah ke Portal Kasus Siswa tanpa membuka tab browser baru.',
      'Klik "Catat Kasus Baru", tarik biodata siswa langsung dari SIMDIK (otomatis mengisi kelas, NIS, dan nama/HP Orang Tua), pilih tingkat Ringan/Sedang/Berat, lalu tulis kronologinya.',
      'Pada kasus yang membutuhkan surat resmi, klik "Buat Surat" lalu isi ketentuan yang diminta Kepala Sekolah / Kesiswaan (Panggilan Ortu PGL, SP 1/2/3, Surat Perjanjian, Berita Acara, atau ketentuan khusus) dan buka di Word Pro untuk disahkan QR.',
      'Akun ber-peran Wali Kelas (walas) otomatis masuk ke portal ini saat login dan dapat langsung menyusun Laporan Bulanan Wali Kelas dalam format Word Pro, .docx, PDF, maupun Excel.'
    ]
  },
  {
    id: 'faq',
    category: 'faq',
    tab: 'about',
    badge: 'Solusi Kendala',
    title: 'FAQ — Pemecahan Masalah Jika Bingung atau Terjadi Kendala',
    summary: 'Kumpulan jawaban cepat untuk kendala yang paling sering ditemui operator sekolah sehari-hari.',
    steps: [
      'Q: Barcode QR menimpa teks "Kepala Sekolah" atau nama pejabat di Surat Keluar -> Solusi: Buka Surat Keluar -> Lihat -> Atur Posisi QR -> klik "Auto-Ruang TTD" (atau ganti ukuran ke 60px), lalu klik Simpan Tata Letak & QR.',
      'Q: Surat sudah masuk Surat Keluar tapi masih ada bagian isi yang salah/kurang rapi -> Solusi: Jika dokumen masih terbuka di Word Pro, klik "Update Surat Keluar" untuk memperbarui arsip yang sama. Jika Word Pro sudah ditutup/direset, buka Surat Keluar -> Lihat -> "Salin jadi Draf Baru" untuk mengedit ulang sebagai nomor baru.',
      'Q: Shortcut Ctrl + N di Chrome malah membuka jendela browser baru -> Solusi: Gunakan Alt + N di browser, atau klik "Pasang App" di pojok kanan atas agar aplikasi berjalan sebagai PWA standalone sehingga Ctrl + N langsung membuat dokumen baru.',
      'Q: Kuota penyimpanan Google Drive di Gudang File tampil 15 GB padahal akun Workspace besar -> Solusi: Klik "Atur Kapasitas" pada widget Kapasitas Penyimpanan di Gudang File atau hubungkan Bridge Apps Script terbaru agar kapasitas asli akun Google Drive terbaca otomatis.',
      'Q: Perubahan belum muncul setelah deploy pembaruan sistem -> Solusi: Lakukan Hard Refresh (Ctrl + F5 di PC atau tutup lalu buka ulang aplikasi PWA di HP).'
    ]
  }
]);

const CATEGORY_TABS = [
  { id: 'all', label: 'Semua Panduan' },
  { id: 'word-pro', label: 'Word Pro & Shortcut' },
  { id: 'outgoing', label: 'Surat Keluar & QR' },
  { id: 'ai', label: 'AI Asisten & OCR' },
  { id: 'mail-merge', label: 'Mail Merge' },
  { id: 'vaults', label: 'Gudang & Drive' },
  { id: 'analytics', label: 'Statistik & Laporan' },
  { id: 'student-cases', label: 'Kasus Siswa' },
  { id: 'faq', label: 'Kendala & Solusi (FAQ)' }
];

let activeAboutCategory = 'all';
let aboutSearchQuery = '';

function escHtml(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getFilteredAboutData() {
  const q = aboutSearchQuery.trim();
  const catFilter = activeAboutCategory;

  let sections = ABOUT_GUIDE_SECTIONS.filter(sec => {
    if (catFilter === 'all') return true;
    if (catFilter === 'ai') return sec.category === 'ai';
    return sec.category === catFilter;
  });

  let shortcuts = WORD_PRO_SHORTCUT_LIST.filter(() => catFilter === 'all' || catFilter === 'word-pro');

  if (q) {
    sections = smartSearchAndRank(sections, q, sec => [
      { value: sec.title, weight: 4.5, isPrimary: true },
      { value: sec.badge, weight: 2.5 },
      { value: sec.summary, weight: 2.4 },
      { value: (sec.steps || []).join(' '), weight: 1.8 }
    ], { enableSevereFallback: false }).map(x => x.item);

    shortcuts = smartSearchAndRank(shortcuts, q, sc => [
      { value: sc.action, weight: 4.5, isPrimary: true },
      { value: sc.keys, weight: 4.0, isPrimary: true },
      { value: sc.group, weight: 2.2 },
      { value: sc.desc, weight: 1.8 }
    ], { enableSevereFallback: false }).map(x => x.item);
  }

  return { sections, shortcuts };
}

function renderAboutBodyHtml(container, onNavigateTab) {
  const contentHost = container.querySelector('#about-dynamic-content');
  if (!contentHost) return;

  const { sections, shortcuts } = getFilteredAboutData();
  const showShortcuts = shortcuts.length > 0;

  if (sections.length === 0 && !showShortcuts) {
    contentHost.innerHTML = `
      <div class="about-empty-card">
        <div>${uiIcon('search', 28)}</div>
        <h4>Tidak ada panduan yang cocok dengan "${escHtml(aboutSearchQuery)}"</h4>
        <p>Coba kata kunci lain seperti <strong>Ctrl+N</strong>, <strong>cubit zoom</strong>, <strong>QR TTD</strong>, <strong>Mail Merge</strong>, atau <strong>Gudang File</strong>.</p>
        <button type="button" id="about-reset-search-btn" class="btn btn-sm btn-primary">Tampilkan Semua Panduan</button>
      </div>
    `;
    contentHost.querySelector('#about-reset-search-btn')?.addEventListener('click', () => {
      aboutSearchQuery = '';
      activeAboutCategory = 'all';
      renderAboutView(container, { onNavigateTab });
    });
    return;
  }

  const sectionsHtml = sections.map(sec => `
    <article class="about-guide-card" data-about-section="${escHtml(sec.id)}">
      <div class="about-guide-head">
        <span class="about-guide-badge">${escHtml(sec.badge)}</span>
        ${sec.tab && sec.tab !== 'about'
          ? `<button type="button" class="btn btn-sm btn-secondary about-jump-btn" data-about-jump="${escHtml(sec.tab)}"><span>Buka Modul</span>${uiIcon('chevronRight', 13)}</button>`
          : ''}
      </div>
      <h3>${escHtml(sec.title)}</h3>
      <p class="about-guide-summary">${escHtml(sec.summary)}</p>
      <ul class="about-steps-list">
        ${(sec.steps || []).map(step => `<li>${escHtml(step)}</li>`).join('')}
      </ul>
    </article>
  `).join('');

  const shortcutsHtml = showShortcuts ? `
    <section class="about-shortcut-panel" aria-label="Daftar Shortcut Keyboard Word Pro">
      <div class="about-shortcut-head">
        <div>
          <h3>${uiIcon('bolt', 16)} <span>Shortcut Keyboard &amp; Gesture Kanvas Word Pro</span></h3>
          <p>Gunakan pintasan cepat standar Microsoft Word berikut langsung saat bekerja di kanvas Word Pro maupun Halaman Kerja.</p>
        </div>
        <button type="button" class="btn btn-sm btn-primary about-jump-btn" data-about-jump="smart-canvas">
          <span>Buka Word Pro</span>${uiIcon('chevronRight', 13)}
        </button>
      </div>
      <div class="about-shortcut-table-wrap">
        <table class="about-shortcut-table">
          <thead>
            <tr>
              <th>Tombol / Gesture</th>
              <th>Aksi Cepat</th>
              <th>Kategori</th>
              <th>Penjelasan</th>
            </tr>
          </thead>
          <tbody>
            ${shortcuts.map(sc => `
              <tr>
                <td><kbd class="about-kbd">${escHtml(sc.keys)}</kbd></td>
                <td><strong>${escHtml(sc.action)}</strong></td>
                <td><span class="about-cat-chip">${escHtml(sc.group)}</span></td>
                <td>${escHtml(sc.desc)}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    </section>
  ` : '';

  contentHost.innerHTML = `
    ${shortcutsHtml}
    <div class="about-guide-grid">
      ${sectionsHtml}
    </div>
  `;

  contentHost.querySelectorAll('[data-about-jump]').forEach(btn => {
    btn.addEventListener('click', () => {
      const targetTab = btn.dataset.aboutJump;
      if (!targetTab) return;
      if (typeof onNavigateTab === 'function') {
        onNavigateTab(targetTab);
      } else {
        document.querySelector(`.nav-tab[data-tab="${targetTab}"]`)?.click();
      }
    });
  });
}

export function renderAboutView(container, { onNavigateTab } = {}) {
  if (!container) return;

  container.innerHTML = `
    <div class="view-atmosphere about-page">
      <div class="view-shell view-shell-fluid about-shell">
        <header class="view-page-header about-hero-header">
          <div class="view-header-lead">
            <div class="view-header-badge">${uiIcon('bookOpen', 24)}</div>
            <div>
              <h2 class="view-title">
                <span>About &amp; Panduan Penggunaan Sistem</span>
                <span class="status-chip status-chip-green">${uiIcon('shieldCheck', 12)}<span>AI DocBuilder • SMP &amp; SMK IT Al-Hawari</span></span>
              </h2>
              <p class="view-subtitle">
                Pusat informasi cara kerja seluruh fungsi aplikasi, daftar lengkap shortcut keyboard Word Pro, gesture cubit zoom kanvas, dan solusi kendala harian. Tekan <kbd class="about-kbd">F1</kbd> atau <kbd class="about-kbd">Ctrl + /</kbd> kapan saja dari kanvas untuk membuka halaman ini.
              </p>
            </div>
          </div>
          <div class="about-hero-search-wrap">
            <div class="icon-input-wrap" style="min-width: 280px; width: 100%;">
              <span class="icon-input-leading" style="color:#64748b;">${uiIcon('search', 15)}</span>
              <input type="search" id="about-search-input" class="icon-input-control"
                value="${escHtml(aboutSearchQuery)}"
                placeholder="Cari fungsi, shortcut (Ctrl+N), atau solusi kendala (mendukung typo)...">
            </div>
          </div>
        </header>

        <div class="about-overview-strip">
          <div class="about-overview-item">
            <strong>Editor Presisi 1:1</strong>
            <span>Kanvas A4/F4 dengan Kop otomatis SMP/SMK, cubit zoom layar sentuh &amp; Ctrl+Scroll, serta shortcut standar MS Word.</span>
          </div>
          <div class="about-overview-item">
            <strong>Otorisasi QR &amp; Anti-Duplikat</strong>
            <span>Bisa terbit QR sah dulu sebelum kunci ke Surat Keluar, dan tersedia Update Surat Keluar selama word masih terbuka.</span>
          </div>
          <div class="about-overview-item">
            <strong>AI Copilot + Gudang Terintegrasi</strong>
            <span>AI mengerti Word Pro, OCR PDF/Office, Mail Merge Multi-Sheet Excel, hingga pengarsipan otomatis Google Drive.</span>
          </div>
        </div>

        <nav class="about-filter-pills" aria-label="Kategori Panduan">
          ${CATEGORY_TABS.map(tab => `
            <button type="button" class="pill-tab ${activeAboutCategory === tab.id ? 'active' : ''}" data-about-cat="${tab.id}">
              ${escHtml(tab.label)}
            </button>
          `).join('')}
        </nav>

        <div id="about-dynamic-content"></div>
      </div>
    </div>
  `;

  renderAboutBodyHtml(container, onNavigateTab);

  const searchInp = container.querySelector('#about-search-input');
  searchInp?.addEventListener('input', (e) => {
    aboutSearchQuery = e.target.value || '';
    renderAboutBodyHtml(container, onNavigateTab);
  });

  container.querySelectorAll('[data-about-cat]').forEach(btn => {
    btn.addEventListener('click', () => {
      activeAboutCategory = btn.dataset.aboutCat || 'all';
      container.querySelectorAll('[data-about-cat]').forEach(b => b.classList.toggle('active', b === btn));
      renderAboutBodyHtml(container, onNavigateTab);
    });
  });
}
