# Document Converter v1.3.0

Aplikasi konversi berbasis browser. Foto, DOCX, PDF, CSV, dan workbook Excel diproses pada perangkat pengguna; dokumen tidak dikirim ke backend aplikasi.

## Fitur

### Photo to PDF
- Upload banyak JPG, PNG, dan WEBP.
- Ambil foto melalui kamera perangkat.
- Drag-and-drop dan kontrol naik/turun untuk mengubah urutan foto.
- Rotasi foto 90 derajat.
- Manual crop dengan delapan handle; crop bersifat opsional per foto.
- Ukuran kertas A4, A5, Letter, dan Legal.
- Orientasi otomatis, portrait, atau landscape.
- Margin halaman, preview, dan nama file khusus.
- Foto tanpa edit memakai file sumber; foto yang diedit dirender ke PNG.

### Word to PDF
- Input DOCX.
- Render DOCX dengan docx-preview.
- Render halaman dengan html2canvas dan jsPDF.
- Mempertahankan tampilan visual, gambar, dan tabel sejauh didukung renderer HTML.
- Hasil PDF berbasis gambar halaman; teks tidak selectable/searchable.

### PDF to Word — Smart
- Membaca teks dan koordinat dengan PDF.js.
- Rekonstruksi paragraf, perkiraan bold/italic, alignment, dan tabel sederhana.
- OCR Indonesia + Inggris dengan Tesseract.js untuk halaman scan tanpa teks digital.
- Opsi menyertakan snapshot halaman PDF di lampiran DOCX.
- PDF-to-Word adalah rekonstruksi, bukan pemulihan struktur Word asli. Layout kompleks dapat berubah.

### Spreadsheet Converter
- CSV ke XLSX.
- XLSX/XLS ke PDF.
- CSV ke PDF.
- XLSX/XLS worksheet ke CSV.
- Membaca beberapa worksheet dan mengekspor satu atau semua worksheet ke PDF.
- Preview data maksimum 50 baris.
- Pilih worksheet aktif, pilih kolom, dan tentukan apakah baris pertama merupakan header.
- Deteksi delimiter CSV (koma, titik koma, tab, pipa) dengan opsi pemilihan manual.
- Encoding CSV: UTF-8, Windows-1252, dan Shift-JIS (bergantung dukungan TextDecoder browser).
- CSV mempertahankan nilai sebagai teks secara default sehingga kode dengan nol di depan tidak berubah.
- Opsi inferensi angka aman saat mengubah CSV ke XLSX. Angka yang memiliki nol di depan atau panjang 10 digit atau lebih tetap sebagai teks.
- PDF tabel multi-halaman dengan pilihan kertas, orientasi, margin, ukuran teks, header berulang, dan nomor halaman.
- Untuk tabel lebar, PDF dapat membagi tabel secara horizontal dan mengulangi kolom pertama.

## Batas dan perilaku penting

- CSV-to-XLSX dibuat dengan SheetJS Community Edition. Pemformatan CSV tidak menyimpan style, formula, atau tipe data asli; nilai diimpor sebagai teks secara default.
- XLSX-to-PDF mengekspor nilai worksheet sebagai tabel. Grafik, PivotTable, macro, conditional formatting, dan tampilan Excel tingkat lanjut tidak dijamin dipertahankan.
- Formula pada Excel ditampilkan berdasarkan nilai terformat/cached yang dapat dibaca dari file. Formula tidak dihitung ulang oleh aplikasi.
- XLSX-to-CSV hanya mengekspor worksheet aktif dan kolom yang dipilih.
- PDF dan DOCX besar dapat memakai banyak RAM. Batas awal file spreadsheet 50 MB; ekspor PDF dibatasi 10.000 baris atau 100.000 sel per proses.
- Hasil PDF tabel dirancang untuk keterbacaan; hasilnya tidak identik dengan tampilan Excel.
- Browser harus mendukung Blob, File.arrayBuffer, TextDecoder, dan download berbasis object URL.

## Persyaratan

- Node.js 22.19.0 atau lebih baru.
- npm.
- Browser modern.

## Instalasi

```bash
npm install
npm run dev