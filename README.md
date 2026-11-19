# Kasir OBE - Aplikasi Warung Geprek

Aplikasi Kasir (POS) dan Pencatat Keuangan UMKM berbasis web modern (PWA) dengan integrasi Google Apps Script (Google Sheets & Google Drive), dirancang untuk performa tinggi, tampilan fluid mobile-first, dan kemudahan deployment statis ke Vercel.

---

## 🚀 Fitur Utama

1. **POS & Kasir Cepat (Tab Ayam & Tab Sempol)**:
   - 6 Paket Menu Utama Ayam Geprek & Bawang (Paket Nasi & Ayam Aja) pada Tab Ayam, serta input penjualan Sempol cepat pada Tab Sempol (dilengkapi konfirmasi hapus transaksi terakhir).
   - Menu pelengkap instan (+ Sambel & + Nasi Putih).
   - Layar rincian pesanan aktif dengan tombol konfirmasi pesanan besar (*giant button*).
   - Indikator total pelanggan harian di header tengah yang otomatis tereset saat berganti hari.
2. **Pencatat Arus Kas & Rekap Fleksibel (Tab Keuangan)**:
   - Kartu ringkasan kas harian (*Pulse Card*) menghitung Kas Bersih, Total Pemasukan (Ayam + Sempol + Manual), dan Total Pengeluaran.
   - Permintaan rekap fleksibel sesuai waktu (`rekap hari ini`, `rekap 7 hari`, `rekap ayam` dengan rincian tiap menu yang terjual, serta `rekap sempol`).
   - Input belanja cepat dengan parser teks alami (misal: `beli ayam 8kg 240rb`).
   - Kamera langsung untuk memotret bukti nota belanja dan otomatis mengunggahnya ke Google Drive.
3. **PWA Standalone & Real-time Sync**:
   - Dukungan Service Worker offline cache (`sw.js`) dan web app manifest (`manifest.json`).
   - Tombol instalasi langsung ke layar utama HP tanpa teks instruksi berbelit.
   - Sinkronisasi instan antar perangkat secara otomatis menggunakan Server-Sent Events (SSE) via `ntfy.sh`.

---

## 📁 Struktur Berkas

```
├── index.html        # Antarmuka SPA PWA (HTML5, Vanilla CSS, JS Native)
├── Code.gs.ts        # Backend Google Apps Script (Web App REST API)
├── manifest.json     # Konfigurasi PWA Standalone & Icon Base64
├── sw.js             # Service Worker PWA (Cache Management)
├── PRD.md            # Product Requirements Document & Klausul Anti-Acak Kode
└── README.md         # Dokumentasi & Panduan Deployment
```

---

## 🛠️ Panduan Setup & Deployment

### 1. Backend Google Apps Script
1. Buka [Google Sheets](https://sheets.google.com) baru untuk database warung Anda.
2. Buka menu **Extensions > Apps Script**.
3. Salin isi berkas [`Code.gs.ts`](file:///d:/Aplikasi%20Warung%20Geprek/Code.gs.ts) ke editor Apps Script.
4. Klik **Deploy > New Deployment**.
   - Pilih type: **Web app**.
   - Execute as: **Me**.
   - Who has access: **Anyone**.
5. Salin URL Web App yang dihasilkan (format: `https://script.google.com/macros/s/.../exec`).
6. Buka [`index.html`](file:///d:/Aplikasi%20Warung%20Geprek/index.html) dan pastikan konstanta `GAS_URL` mengarah ke URL Web App tersebut.

### 2. Frontend Deployment ke Vercel
Karena proyek ini berbasis frontend statis murni:
1. Hubungkan repositori GitHub proyek ini ke akun [Vercel](https://vercel.com).
2. Konfigurasi project di Vercel:
   - **Framework Preset**: *Other*
   - **Root Directory**: `./`
   - **Build Command**: Kosongkan (tidak memerlukan build step)
   - **Output Directory**: `./`
3. Klik **Deploy**. Aplikasi langsung online dengan dukungan HTTPS otomatis (syarat mutlak PWA & akses kamera).

---

## 🎨 Standar Desain
- Mengadopsi prinsip **Apple Design** & **Ergonomi UI**:
  - Sentuhan fisik tombol responsif dengan *spring cubic-bezier*.
  - Hit area tombol minimal 44px untuk kenyamanan jempol kasir.
  - Tipografi proporsional dengan angka tabular (`tabular-nums`) untuk kejelasan angka finansial.
  - Palet warna hangat ramah mata dengan aksen *burnt orange* `#C2410C`.
