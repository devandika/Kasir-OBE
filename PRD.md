# Product Requirements Document (PRD)
# Sistem Kasir & Pencatat Keuangan UMKM "Kasir OBE" (Warung Geprek)

> **KLAUSUL MUTLAK PERLINDUNGAN KODE (ANTI-ACAK KODE):**  
> *"Jika ada perubahan yang diminta oleh user di kemudian hari, FOKUS HANYA PADA HAL TERSEBUT. Jangan pernah mengutak-atik, mengubah, mengganti, atau MENGHAPUS file/fungsi/kode yang tidak berhubungan dengan perubahan yang diminta!"*

---

## 1. Deskripsi & Tujuan Proyek
Kasir OBE adalah aplikasi kasir (Point of Sale / POS) dan pencatat arus kas keuangan berbasis web (Progressive Web App / PWA) yang dirancang khusus untuk operasional harian warung makan ayam geprek (UMKM). Aplikasi ini mengintegrasikan kemudahan antarmuka kasir mobile-first yang responsif dengan backend Google Workspace (Google Apps Script, Google Sheets sebagai database utama, dan Google Drive untuk penyimpanan bukti nota fisik), serta siap di-deploy secara instan ke Vercel sebagai aplikasi web statis berkecepatan tinggi.

---

## 2. User Persona & Alur Pengguna (User Flow)
- **Persona Utama**: Kasir / Operator Warung Geprek yang membutuhkan kecepatan input pesanan di jam sibuk, pencatatan nota belanja bahan baku tanpa ribet, serta visibilitas kas masuk/keluar harian secara real-time.
- **Alur Pengguna (Tab Ayam)**:
  1. Pelanggan datang dan memesan kombinasi menu ayam geprek.
  2. Kasir mengetuk kartu menu (Nasi Ayam Krispy, Nasi Ayam Bawang, Ayam Krispy Geprek, Ayam Bawang Geprek, Ayam Krispy Utuh, Ayam Bawang Utuh, Sambel, Nasi Putih).
  3. Kasir meninjau ringkasan porsi dan total bayar, lalu menekan tombol **Pilih Menu / Enter**.
  4. Layar Rincian Pesanan Aktif terbuka. Kasir menerima pembayaran dan menekan **"Selesai & Pembeli Berikutnya"**.
  5. Pesanan tersimpan ke lokal & otomatis terkirim ke sheet `Ayam`. Kotak total pelanggan di header tengah bertambah 1.
- **Alur Pengguna (Tab Keuangan)**:
  1. Kasir melihat ringkasan Kas Bersih hari ini (Pemasukan dari total pesanan dikurangi pengeluaran belanja).
  2. Kasir mencatat belanja bahan baku dengan mengetik cepat (contoh: `beli ayam 8kg 240rb`) atau memotret nota belanja dengan tombol kamera.
  3. Data langsung tersimpan ke sheet `Log_Transaksi` dan foto nota terunggah ke Google Drive.

---

## 3. Fitur Utama & Kriteria Penerimaan (Acceptance Criteria)

### A. PWA & Instalasi Langsung (Tanpa Tutorial)
- **Kriteria**:
  - Menggunakan file ikon PNG terpisah (`icon-192.png`, `icon-512.png`) yang di-cache di `sw.js` agar lolos verifikasi WebAPK dan PWA criteria Chrome di semua OS Android.
  - Tombol **Install** di header kanan langsung memicu dialog instalasi native browser secara instan (`deferredPrompt.prompt()`).
  - **Dilarang memunculkan tutorial/panduan/modal apapun**.
  - Jika instalasi berhasil diterima pengguna: tombol install langsung hilang dan pengguna lanjut menggunakan aplikasi.
  - Jika instalasi gagal atau prompt browser tidak tersedia: tampilkan notifikasi toast sederhana: *"Gagal menginstall"*.

### B. Sinkronisasi Pemasukan Akurat dari Sheet Ayam & Sempol
- **Kriteria**:
  - Pada kartu ringkasan keuangan atas (*Pulse Card*), nilai **Pemasukan (+Rp ...)** dihitung secara otomatis dari akumulasi total transaksi di sheet `Ayam` dan `Sempol` pada tanggal yang aktif, ditambah transaksi pemasukan manual jika ada.
  - Menggunakan deteksi kolom dinamis di Apps Script dan self-healing di frontend agar `totalPrice` selalu terhitung akurat sesuai nominal Rupiah.
  - Kas Bersih = Total Pemasukan (Ayam + Sempol + Manual) - Total Pengeluaran Log Transaksi.

### C. Indikator Total Pelanggan Harian di Header Tab Ayam & Sempol
- **Kriteria**:
  - Posisi: Header atas bagian tengah (antara judul "Kasir OBE" dan input tanggal).
  - Visibilitas: **Hanya tampil ketika Tab Ayam atau Tab Sempol aktif**. Saat Tab Keuangan aktif, elemen ini disembunyikan.
  - Tampilan: Kotak minimalis modern, **hanya berupa angka tebal tanpa teks tambahan**.
  - Logika: **Dihitung langsung dari total baris pesanan pada tanggal tersebut** dari `ordersHistory` / `sempolHistory` yang tersinkronisasi dengan spreadsheet.
  - Multi-Perangkat: Nilai otomatis sama dan sinkron di semua HP yang membuka aplikasi web.
  - Otomatis tereset sesuai tanggal aktif yang dipilih atau saat berganti hari.

### D. Kolom Jumlah Harian & Baris Jeda Kosong Berwarna
- **Kriteria**:
  - Pada sheet `Log_Transaksi`: Kolom 8 `Total Harian (Rp)`.
  - Pada sheet `Ayam`: Kolom 14 `Total Harian (Rp)`.
  - Nilai total harian **hanya ditampilkan pada baris pertama untuk setiap tanggal**.
  - **Baris Jeda Harian**: Baris pembatas antar hari **tetap ada dan tetap diberi warna pembeda** (merah muda di Log, hijau muda di Ayam), namun **seluruh sel di baris jeda tersebut dikosongkan (tanpa teks/angka rekap)**.

### E. Pewarnaan Kuning Sel Pesanan (Nilai >= 1) & Data Historis
- **Kriteria**:
  - Pada sheet `Ayam`, setiap sel pada kolom kuantitas menu dan total porsi (Kolom D sampai L: *Nasi Ayam Krispy, Nasi Ayam Bawang, Ayam Krispy Geprek, Ayam Bawang Geprek, Ayam Krispy Utuh, Ayam Bawang Utuh, + Sambel, + Nasi Putih, Total Porsi*) yang bernilai 1 atau lebih (`>= 1`, bukan 0) otomatis diberi warna latar **kuning** (`#FEF08A`), teks tebal (**bold**), dan warna teks kontras (`#713F12`).
  - Sel yang bernilai 0 tetap berlatar putih (`#FFFFFF`) dengan warna teks abu-abu redup (`#71717A`) sehingga mata kasir/owner langsung terfokus pada menu yang dipesan.
  - Data pada tanggal-tanggal sebelumnya (data historis) otomatis ikut terformat kuning ketika `rapikanJedaHarianPesanan` atau `buatHeaderTabel` dijalankan.
  - Dilengkapi aturan *Conditional Formatting* native Google Sheets (`D2:L` `>= 1`) dan menu UI custom `"Kasir OBE"` > `"Perbarui Format & Warna Tabel (Log, Ayam & Sempol)"`.

### F. Penyeragaman Menu Nasi (Penggabungan Tanpa Varian Geprek/Utuh)
- **Kriteria**:
  - Seluruh menu paket nasi diseragamkan menjadi 2 menu utama tanpa perbedaan geprek atau utuh:
    1. **Nasi Ayam Krispy** (Rp 10.000)
    2. **Nasi Ayam Bawang** (Rp 10.000)
  - Varian "Geprek" dan "Utuh" hanya berlaku untuk menu **Ayam Aja (Tanpa Nasi)** karena perbedaan nominal harga:
    - Ayam Krispy Geprek (Rp 8.000) vs Ayam Krispy Utuh (Rp 7.000)
    - Ayam Bawang Geprek (Rp 8.000) vs Ayam Bawang Utuh (Rp 7.000)
  - **Migrasi Data Historis di Sheet**:
    - Seluruh kolom legacy (seperti *Nasi Krispy Geprek* + *Nasi Krispy Utuh*, dan *Nasi Bawang Geprek* + *Nasi Bawang Utuh*) secara dinamis dijumlahkan dan digabungkan menjadi 1 kolom masing-masing (*Nasi Ayam Krispy* dan *Nasi Ayam Bawang*).
    - Kolom berlebih di sebelah kanan (kolom 15+) otomatis dihapus sehingga struktur sheet `Ayam` kembali bersih dan resmi 14 kolom.
    - Teks rincian pesanan lampau otomatis dinormalisasi tanpa embel-embel `(Geprek)` / `(Utuh)` untuk menu nasi.

---

## 4. Spesifikasi Visual & UI Ergonomics (Standar Apple Design & Anti-Font Kerdil)
- **Layout**: Mobile-first centered frame (maksimal 430px dengan border radius 34px dan drop shadow saat dibuka di layar lebar/desktop).
- **Palet Warna**:
  - Canvas: `#F6F4F0` (warm ivory)
  - Card: `#FFFFFF`
  - Aksen Utama: `#C2410C` (burnt orange / cabai geprek)
  - Pemasukan (In): Latar `#DCFCE7`, teks `#14532D`
  - Pengeluaran (Out): Latar `#FEE2E2`, teks `#7F1D1D`, border `#FCA5A5`
  - Header / Footer: `#18181B` (zinc-900) dengan elemen translucent backdrop blur (16px)
- **Standar Tipografi (Prinsip 2.G)**:
  - Font Family: `-apple-system, BlinkMacSystemFont, "SF Pro Display", "SF Pro Text", "Segoe UI", Roboto, sans-serif`
  - Body / Input / Tombol Utama: Minimal 14px – 15px.
  - Angka Keuangan & Pelanggan: Wajib menggunakan `font-variant-numeric: tabular-nums` dengan `font-weight: 700–800`.
  - Hit area tombol interaktif: Minimal tinggi/lebar 44px untuk kenyamanan sentuhan kasir.

---

## 5. Struktur Arsitektur & Tech Stack
- **Frontend**: Vanilla HTML5, Vanilla CSS3 kustom, Vanilla JavaScript (ES6+), PWA (`manifest.json` & `sw.js`).
- **Hosting Frontend**: Vercel (Static Web Deployment).
- **Backend**: Google Apps Script Web App (`Code.gs.ts` deployed as Web App executable).
- **Database**: Google Spreadsheet (`Log_Transaksi`, `Ayam`, & `Sempol`).
- **Media Storage**: Google Drive (Folder `Nota_Belanja_Kasir_OBE`).
- **Real-Time Push**: Server-Sent Events (SSE) via `ntfy.sh` (topic `geprek_sync_AKfycbxcujp0SqlErsNDAs9V`).

---

## 6. Scope Boundary (Batasan Lingkup)
- Kode backend [`Code.gs.ts`](file:///d:/Aplikasi%20Warung%20Geprek/Code.gs.ts):
  1. Penataan 14 kolom pas pada sheet `Ayam` (menu nasi disatukan menjadi Nasi Ayam Krispy & Nasi Ayam Bawang tanpa embel-embel geprek/utuh), beserta auto-migrasi dari sheet lama `Pesanan`.
  2. Pewarnaan kuning `#FEF08A` pada sel kuantitas menu $\ge 1$.
  3. Sisipan baris jeda kosong berwarna `#DCFCE7` saat pergantian tanggal, dan data tanggal baru diletakkan di bawah baris berwarna tersebut.
  4. Perhitungan jumlah baris pesanan resmi per tanggal (`customerCounts`) yang dikirim ke aplikasi.
- Kode frontend [`index.html`](file:///d:/Aplikasi%20Warung%20Geprek/index.html):
  1. Pengiriman data pesanan 14 kolom murni tanpa properti lama.
  2. Perhitungan jumlah total pelanggan berbasis data resmi server (Google Sheet) dengan `localStorage` sebagai cadangan offline saat sinyal terputus.
  3. Sinkronisasi berkala 8 detik dan SSE push sehingga ketika ada baris pesanan dihapus di Google Sheet, angka di semua perangkat langsung berkurang secara serempak.
  4. Tombol install PWA langsung tanpa pop-up tutorial.

