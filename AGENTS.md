# AGENTS.md - Direktori Skill Proyek

> Berkas ini mendaftar secara khusus skill-skill yang wajib dipatuhi dan dimuat dalam proyek ini.  
> Seluruh asisten AI yang mengerjakan proyek ini **WAJIB** membaca file ini dan memuat aturan dari skill yang terdaftar di bawah menggunakan `read_file` saat menjalankan tugas terkait.

---

## Daftar Skill Terpilih

| No | Nama Skill | Lokasi File (Path) | Peran & Alasan Dipilih |
| :---: | :--- | :--- | :--- |
| 1 | `apple-design` | `file:///C:/Users/WORKPLUS/.gemini/config/skills/apple-design/SKILL.md` | Standar utama ergonomi visual & tipografi optis (anti-font kerdil, ukuran teks terbaca, material header translucent, dan respons taktil instan) sesuai spesifikasi desain proyek. |
| 2 | `make-interfaces-feel-better` | `file:///C:/Users/WORKPLUS/.gemini/config/skills/make-interfaces-feel-better/SKILL.md` | Detail rekayasa UI presisi: angka wajib `tabular-nums`, concentric border-radius, optical alignment, hit area minimal 40-44px, text wrapping rapi, dan larangan `transition: all`. |
| 3 | `emil-design-eng` | `file:///C:/Users/WORKPLUS/.gemini/config/skills/emil-design-eng/SKILL.md` | Disiplin micro-interaction dan transisi komponen cepat (<250ms ease-out) agar antarmuka kasir dan dashboard terasa sigap, tenang, dan tidak berlebihan. |
| 4 | `antislop` | `file:///C:/Users/WORKPLUS/.gemini/config/skills/antislop/SKILL.md` | Filter pencegah pola generik AI: melarang badge dekoratif berlebihan (R-09), melarang border aksen 1 sisi (R-39), menjamin kontras WCAG AA (R-25), kelengkapan state kosong/memuat/gagal (R-27), dan responsivitas penuh HP hingga layar lebar (R-03). |
| 5 | `grafix` | `file:///C:/Users/WORKPLUS/.gemini/config/skills/grafix/SKILL.md` | Standar visualisasi grafik deret waktu berbasis Chart.js: kurva area bergradien vertikal lembut, multi-sumbu tanpa grid tumpang-tindih, penanganan celah data jujur (`null`), dan tooltip kontras tinggi. |
| 6 | `dashboard-builder` | `file:///C:/Users/WORKPLUS/.gemini/config/skills/dashboard-builder/SKILL.md` | Arsitektur informasi dashboard operasional: menyusun panel berdasarkan pertanyaan bisnis nyata (tren pelanggan, komposisi menu, fluktuasi harga bahan baku per satuan) dan memangkas panel kosmetik. |
| 7 | `karpathy-guidelines` | `file:///C:/Users/WORKPLUS/.gemini/config/skills/karpathy-guidelines/SKILL.md` | Disiplin perubahan kode bedah presisi (*surgical changes* & *simplicity first*) agar modifikasi hanya menyentuh fitur yang diminta tanpa mengganggu logika kasir dan sinkronisasi yang sudah berjalan. |

---

## Instruksi Eksekusi untuk Asisten AI

1. **Pemuatan On-Demand:** Jangan mengandalkan ringkasan otomatis global yang terpotong. Saat mengerjakan tugas terkait domain di atas, asisten **WAJIB** membaca instruksi lengkap dari tautan path skill terpilih di atas menggunakan perkakas `read_file`.
2. **Kepatuhan Terhadap Standar:** Seluruh implementasi kode wajib mematuhi panduan desain, batas toleransi, dan checklist dari skill yang telah dikunci di dalam berkas ini.
3. **Integritas Konfigurasi:** Jangan mengganti atau menambah skill secara sembarangan tanpa melewati evaluasi kebutuhan fungsional proyek.
