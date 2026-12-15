# Changelog

Semua perubahan penting pada **Sekawan DocMate** dicatat di berkas ini.

## [v1.1.0] - 2026-12-15

### Ditambahkan
- **Perapian Format Dokumen Multi-Halaman (`/rapikan`)**: Halaman khusus untuk merapikan naskah panjang (skripsi/makalah A4 `4-4-3-3`, proposal kegiatan `3-3-2,5-2,5`, dan dokumen umum bersih) dalam **Mode Format Saja (0 Kuota AI)** maupun **Mode AI Bertahap** (`polishDocumentChunks`) untuk perbaikan typo/EYD.
- **Ekstraksi `.docx` & Ekspor A4 Lengkap**: Unggah berkas `.docx` langsung di browser melalui `JSZip` (`extractTextFromDocxFile`), pratinjau statistik (`Paragraf`, `BAB / Bagian`, `Sub-Bab`, `Baris Dihapus`), serta unduh `.docx` berstandar A4 (indentasi 1,25 cm, page break tiap BAB, dan hanging indent Daftar Pustaka).
- **Perapian In-Place MS Word (`formatWordDocumentInPlace`)**: Merapikan dokumen aktif atau bagian terblok langsung di MS Word sambil menjaga tabel dan gambar (`inlinePictures`) tetap aman.
- **Pemulihan Limit 429 Cerdas**: Auto-retry 1x pada jeda RPM singkat (`<= 15s`), sakelar **Auto-Fallback ke Model Cadangan saat Limit 429** di Pengaturan, serta tombol aksi 1-klik pindah ke model cadangan dan coba ulang otomatis pada `ToastBanner`.
- **Pintu Pasang Langsung Office 365 di Beranda**: Kartu unduh installer `.bat` langsung di Beranda Web Studio tanpa mewajibkan pengisian API Key terlebih dahulu di browser.

### Diperbarui
- **Pembuatan Surat (`/surat`)**: Kolom `Ditujukan Kepada` kini opsional untuk Surat Pernyataan, Surat Kuasa, dan Surat Tugas; penambahan chip cepat `Surat Pernyataan` & `Surat Tugas`; sakelar `Pertahankan margin halaman aktif`; penyisipan HTML terstruktur (`buildFormattedLetterHtml`) dengan tabel tanpa border agar titik dua (`:`) sejajar vertikal dan tanda tangan 2 kolom untuk surat kuasa/perjanjian.
- **Installer & Manifest Office 365 (`v1.1.0.0`)**: Pembaruan `public/office/manifest.xml` ke versi `1.1.0.0` dan peningkatan `public/office/install-sekawan-docmate.bat` dengan self-elevate UAC untuk `net share` UNC (`\\COMPUTERNAME\SekawanDocMateAddin`) serta pendaftaran `TrustedCatalogs` + fallback `WEF\Developer`.
- **Navigasi & Pengaturan**: Penambahan rute `/rapikan` di sidebar, navigasi mobile, dan `sitemap.xml`; badge versi `v1.1.0`; serta sinkronisasi label riwayat `'formatter'` (`Rapikan Format`).

## [v1.0.0] - 2026-12-14

### Rilis Awal
- **Web Studio & Add-in MS Word / Excel 365**: Antarmuka *Meja Editor Editorial* (Dark Obsidian default + Light Warm Paper, anti-FOUC, responsif 360px/390px/1440px).
- **Fitur Utama**: Buat Surat Rapi (`/surat`), Scan & Ubah Foto/PDF/Screenshot `Ctrl+V` (`/scan`) dengan penanda `[cek ulang?]`, Parafrase & Humanizer (`/parafrase`), Asisten Rumus `;` / `,` & Olah Data Massal Excel (`/excel`), Asisten Editor Cepat (`/chat`), Riwayat Kerja Lokal (`/riwayat`), dan Pengaturan BYOK Gemini (`/pengaturan`).
- **20 Pondasi Siap Huni**: `sitemap.xml`, `robots.txt`, `favicon.svg`, meta OG/Twitter, JSON-LD `Organization` & `SoftwareApplication`, Custom 404, validasi form + honeypot + tracking, `ErrorBoundary`, dan `safeStorage` lokal.
