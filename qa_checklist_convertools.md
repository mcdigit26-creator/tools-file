# QA Checklist — Convertools

- **Versi Cache (`sw.js`):** `convertools-v___`
- **Tanggal Uji:** `____-__-__`
- **Perangkat / Browser:** `[ ] PC (Chrome/Edge)` · `[ ] HP Android (Chrome PWA)` · `[ ] iOS/Lainnya`

---

## A. Smoke Test & Tampilan Dasar
- [ ] Aplikasi terbuka normal tanpa error merah milik `js/*.js` di Console DevTools
- [ ] Mode terang & Mode gelap (`Dark Mode`) terbaca jelas, tidak ada teks hilang
- [ ] Margin kiri-kanan kartu simetris di HP (tidak melebar ke kanan)
- [ ] Scroll roda mouse (PC) & sentuhan layar (HP) berjalan lancar
- [ ] Ikon Info `(i)` & tautan footer membuka modal **Tentang Convertools**
- [ ] Modal Info: teks paragraf rata kiri-kanan rapi, catatan AI 1 baris, tombol sejajar, tertutup via `X`, `Tutup`, backdrop, & `Esc`

## B. Tab Gambar & Pasfoto AI
- [ ] Sub-mode Kompres: konversi ke WebP/JPG/PNG berjalan, slider kualitas & preset berfungsi
- [ ] Sub-mode Kompres: tombol Unduh & Salin ke Clipboard bekerja, file terbuka normal
- [ ] Sub-mode Pasfoto: akordion pengaturan terbuka/tutup rapi di HP
- [ ] Sub-mode Pasfoto: drag posisi, Zoom, Putar (`-45°` s/d `+45°`), Mirror, Reset Posisi & Garis bantu akurat
- [ ] Sub-mode Pasfoto: Hapus Background AI (ONNX/Imgly) berjalan & warna Merah/Biru/Putih/Custom instan setelah cutout selesai
- [ ] Sub-mode Pasfoto: Mode Warna Berwarna & Hitam Putih (B&W) sesuai pratinjau
- [ ] Sub-mode Pasfoto: hasil Satuan, Kertas 4R, & A4 terunduh rapi dengan garis potong

## C. Tab PDF
- [ ] Kompres PDF menghasilkan file valid & bisa dibuka di PDF viewer
- [ ] Gambar → PDF (banyak gambar) rapi tanpa gambar terpotong
- [ ] PDF → Gambar menampilkan pratinjau & ZIP unduhan bisa diekstrak
- [ ] Gabung PDF (2+ file) urutannya sesuai daftar & semua halaman lengkap

## D. Tab Word (`.docx`)
- [ ] Kompres DOCX mempertahankan teks/tabel & file tetap bisa dibuka tanpa peringatan *corrupt* di Word
- [ ] DOCX → PDF (Raster): margin, kop surat, logo kiri/kanan, & tabel multi-halaman tidak terpotong
- [ ] DOCX → PDF (Vektor / Cetak Langsung): teks bisa diblok/salin, ukuran kertas tepat, warna tabel ikut tercetak (`Background graphics`)
- [ ] DOCX campuran *portrait* + *landscape* tidak berubah menjadi ukuran kertas persegi
- [ ] DOCX → Teks menghasilkan isi teks bersih
- [ ] Gabung DOCX (2+ file): tombol naik/turun urutan, hapus, `Hapus Semua`, & `Page Break` berfungsi

## E. Tab PowerPoint (`.pptx`)
- [ ] Kompres PPTX tetap bisa dibuka normal di PowerPoint/Slides
- [ ] Ekstrak Gambar menghasilkan galeri & ZIP valid
- [ ] Ekstrak Teks Slide berurutan per slide

## F. PWA, Offline, Back Guard & Exit Flow
- [ ] `sw.js` versi baru aktif setelah 1–2 menit *commit* & tutup-buka aplikasi
- [ ] Tombol Install tidak muncul saat aplikasi sudah dibuka dari ikon PWA (`standalone`)
- [ ] Mode Offline (matikan WiFi/Data): halaman utama tetap terbuka & fitur non-AI lokal tetap berjalan
- [ ] `manifest.json` live: `"name"` & `"short_name"` sudah `"Convertools"` tanpa keterangan panjang
- [ ] Alur tombol Back HP: pindah tab → Back kembali ke tab awal → modal konfirmasi keluar muncul di tengah layar
- [ ] Klik `Tetap di Aplikasi` kembali normal; klik `Keluar` menyembunyikan seluruh workspace & menampilkan kartu **Aplikasi Ditutup**
- [ ] Klik `Masuk Kembali ke Aplikasi` memulihkan workspace & Back Guard kembali aktif

## G. Uji Negatif, Edge-Case & Keamanan Cepat
- [ ] Unggah file salah format (misal `.jpg` diganti nama `.docx`) → ditolak rapi dengan pesan toast, aplikasi tidak macet
- [ ] Nama file uji berbahaya seperti `"><img src=x onerror=alert(1)>.docx` → tampil sebagai teks biasa, TIDAK memunculkan alert pop-up
- [ ] File kosong / sangat besar → ditolak aman oleh pembatas `safeLoadZip` tanpa membuat tab hang/crash
- [ ] Cek tab Network saat menjalankan Pasfoto AI & PDF (setelah CSP aktif): tidak ada pemblokiran tak terduga di Console
- [ ] Uji 1x kembali ke fitur lama yang tidak disentuh pada update ini (*regression check*)

---

## Template Laporan Bug Mini

```text
Lingkungan : [Perangkat / OS / Browser, mis. Android 14 / Chrome PWA]
Langkah    : 1) ... 2) ... 3) ...
Aktual     : [Apa yang terjadi sekarang]
Diharapkan : [Seharusnya bagaimana]
Console    : [Salin pesan error merah dari DevTools jika ada, atau tulis "tidak ada"]
```