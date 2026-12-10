
### **Prioritas 1 — Performa, Stabilitas Cloud & Kecepatan Muat (Paling Krusial)**

1. **Perbaiki Auto-Save Cloud `save_private_workspace` agar Tidak Gagal `413` (> 6 MB)**

* **Kondisi saat ini:** Di state.js dan workspaceClient.js, `savePrivateWorkspaceCloud` masih mengirim draf pribadi + `smartDocument` + hingga 60 riwayat `chatSessions` secara mentah **tanpa kompresi Gzip** dan masih membawa base64 gambar Kop/TTD berulang (tercatat **18× error `HTTP 413`** dalam 1 jam terakhir).
* **Update:** Pangkas duplikasi base64 media di snapshot draf pribadi, tambah kompresi **Gzip (`CompressionStream`)** + dukungan *chunked upload* otomatis di workspace.mjs. Payload akan turun drastis menjadi **< 300 KB**.

1. **Percepat Loading Awal (`bootstrap`) dari `~16,3 MB (8,9 – 9,7 detik)` → `< 1 MB (< 1 detik)`**
   * **Kondisi saat ini:** handleBootstrap mengirim **seluruh** isi `letterVault` (beserta isi HTML & riwayat versi tiap dokumen), seluruh `outgoingLetters`, dan seluruh `kopGallery` dalam satu JSON raksasa saat login/reload—nyaris menyentuh batas timeout **10 detik** Netlify.
   * **Update:** Terapkan *lazy-loading* isi dokumen untuk `letterVault` (sama seperti `get_outgoing_detail` untuk Surat Keluar): saat awal hanya kirim daftar ringkas + metadata, lalu tarik isi lengkapnya hanya ketika surat dibuka ke kanvas.
2. **Hemat Bandwidth `poll_updates` (Saat Ini ~7,25 MB/jam)**
   * **Kondisi saat ini:** Di workspace.mjs dan liveSync.js, setiap kali ada perubahan status ACC (`changed: true`), server mengirim ulang seluruh array `outgoingLetters`.
   * **Update:** Kembalikan *delta* item yang baru berubah saja + kompresi respons agar sinkronisasi live nyaris instan dan super irit kuota.
3. **Lazy-Load Bundle Editor (`unifiedEditor.bundle.js` 605,9 KB) & Kompresi Aset Gambar**
   * **Kondisi saat ini:** unifiedEditorBridge.js meng-import `unifiedEditor.bundle.js` (**605,9 KB**) sejak halaman baru dibuka, padahal hanya dipakai saat user membuka AutoRecover atau ProseMirror. Gambar latar seperti `Calm Green Wave Gradient Background.png` di `img/` juga berukuran ~1,44 MB di log bandwidth.
   * **Update:** Ubah menjadi *dynamic `import()`* saat dibutuhkan, serta konversi gambar latar/ikon besar ke **WebP** agar halaman login & kanvas pertama kali terbuka jauh lebih cepat.

---

### **Prioritas 2 — Kelancaran & Fitur Baru di Kanvas (Word Pro & Lembar Kerja)**

1. **Pratinjau Cetak PDF Vektor 1:1 Langsung di Layar (Sebelum Print)**

* **Update:** Tambahkan modal **"Pratinjau Cetak"** dengan navigasi halaman `1..N` dan zoom tepat memakai mesin `vectorPdfEngine.js`. Anda bisa memastikan letak Barcode QR, Kop, tabel SPPD, & nomor halaman persis 100% di layar *sebelum* menekan Print atau mengunduh PDF.

1. **Snap Alignment Guides Saat Menggeser Barcode QR & TTD**
   * **Update:** Saat menyeret Floating QR atau gambar TTD di qrFloatingHelper.js dan imageCanvasHelper.js, munculkan **garis bantu magnetik ( *smart guides* )** agar QR otomatis sejajar rata kiri atau pas di tengah antara baris `Kepala Sekolah` dan nama penandatangan.
2. **Penggaris CM Interaktif (Geser Margin & Inden Langsung seperti MS Word)**
   * **Kondisi saat ini:** Di workspaceShellHelper.js, penggaris horizontal & vertikal CM masih berupa tampilan pasif.
   * **Update:** Aktifkan handle *drag-and-drop* pada penggaris atas untuk mengubah **Margin Kiri/Kanan** maupun **Inden Baris Pertama Paragraf** secara langsung.
3. **Header, Footer Teks Kustom, & Watermark Dokumen Nyata**
   * **Kondisi saat ini:** Tombol **Header/Footer** (`#smart-btn-insert-header-footer` di smartWordCanvas.js) baru membuka pengaturan Nomor Halaman saja.
   * **Update:** Tambah **Header/Footer kustom** (mis. nomor berkas/nama unit berulang di tiap halaman) serta **Watermark** (*"DRAFT"*, *"RAHASIA"*, *"SALINAN"*) yang tampil seragam di kanvas, PDF Vektor, dan `.docx`.
4. **Optimasi Pengetikan Dokumen Panjang & Eliminasi `execCommand`**
   * **Kondisi saat ini:** Pengetikan di smartWordCanvas.js masih memicu `reflowPagination()` + `pushUndoSnapshot()` (`JSON.stringify` semua halaman) dengan `document.execCommand()` yang berisiko menyebabkan lag ringan pada dokumen tebal.
   * **Update:** Debounce cerdas + diffing HTML untuk Undo agar mengetik di dokumen 10+ halaman tetap mulus, atau perlahan memindahkan toolbar langsung ke mesin ProseMirror inline.
5. **Tampilan 2 Halaman Berdampingan ( *Two-Page Side-by-Side View* )**
   * **Update:** Untuk surat multi-halaman (seperti Surat Tugas hal 1 + SPPD hal 2–3), tombol tampilan **2 Halaman Berdampingan** sangat memudahkan pengecekan keselarasan isi sekaligus.

---

### **Prioritas 3 — Produktivitas Operasional Sekolah & Keamanan Data**

1. **Pemeriksaan Otomatis ( *Pre-Flight Check* ) Sebelum Sahkan Dokumen**

* Memberi peringatan ringan jika saat klik **Sahkan Dokumen** masih ada teks template yang tertinggal (mis. `_______`, `Yth. ...............`, nomor surat masih `-`, atau Kop/unit `SMK`/`SMP` belum cocok dengan isi surat).

1. **Aksi Massal (Bulk Actions) di Surat Keluar & Antrean ACC**

   * Centang banyak surat untuk **ACC Massal (Kepsek)**, **Unduh ZIP PDF Sekaligus**, atau **Arsip ke Google Drive Sekaligus**.
2. **Backup & Restore Data Cloud 1-Klik**

   * Mengunduh cadangan terenkripsi/terkompres seluruh Gudang Surat, Arsip Surat Keluar, Surat Masuk, Kop, & Pengguna ke satu berkas lokal (sekaligus siap menjadi file migrasi bila suatu saat pindah ke Hostinger VPS/Node.js).
