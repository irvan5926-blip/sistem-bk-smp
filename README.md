# Sistem Terpadu BK SMP/MTs

Aplikasi Bimbingan & Konseling untuk **SMP / MTs**, dibangun di atas
**Google Apps Script + HTML** (web app), dengan **Google Spreadsheet**
sebagai database. Versi ini diadaptasi dari Sistem BK Terpadu SMA/SMK/MA
sehingga seluruh terminologi, AKPD, dan modul Alumni sudah disesuaikan
dengan kebutuhan jenjang SMP.

## Isi Repo

| File | Fungsi |
| --- | --- |
| `Code.gs` | Backend Google Apps Script (login, CRUD, AKPD, alumni, RPL, dll). |
| `index.html` | Tampilan web app (Tailwind CSS + Phosphor Icons + Chart.js). |

## Cara Deploy

1. Buka [script.google.com](https://script.google.com) → **New Project**.
2. Ubah nama project menjadi *Sistem BK SMP*.
3. Hapus isi file `Code.gs` bawaan, lalu **paste** isi
   [`Code.gs`](./Code.gs) dari repo ini.
4. **Add file → HTML**, beri nama `index` (tanpa ekstensi), lalu paste
   isi [`index.html`](./index.html).
5. Klik **Deploy → New deployment → Web app**.
   - *Execute as*: **Me**
   - *Who has access*: **Anyone** (atau sesuaikan kebutuhan).
6. Buka URL web app yang dihasilkan. Login admin awal:
   `admin / admin123`.
7. Sekali saja: dari editor Apps Script jalankan fungsi `initDB()`
   untuk membuat seluruh sheet & seed AKPD.

## Penyesuaian SMP

- **Branding** → "Sistem BK Terpadu SMP".
- **Pengaturan Sekolah** → placeholder `SMP / MTs ...`.
- **AKPD bidang Karir (13 item)** → fokus pemilihan **SMA / SMK / MA**,
  pengenalan profesi, hubungan mata pelajaran SMP dengan jenjang
  berikutnya. Bidang Pribadi/Sosial/Belajar dipertahankan.
- **Modul Alumni / Tracer Study** → status pasca-lulus diganti menjadi
  `Lanjut SMA / Lanjut SMK / Lanjut MA / Pondok Pesantren / Tidak
  Lanjut / Lainnya`. Kartu statistik, donut, & label "institusi"
  menyesuaikan.
- **Contoh kelas** di placeholder/sample → `VII-A`, `VIII-B`, `IX-C`,
  `Bimbingan Karir Kelas IX`, `Pilihan sekolah lanjutan`.
- **Heuristik kategori bidang AKPD** → kata kunci tambahan
  `sekolah lanjutan / sma / smk / ma / pesantren` agar pertanyaan
  klien dikategorikan dengan benar.

## Yang TIDAK Diubah

- Skema sheet (`Users`, `Layanan`, `Permintaan`, `AKPD_Item`,
  `AKPD_Respon`, `BukuPribadi`, `Anekdot`, `Laiseg`, `BukuTamu`,
  `JurnalGuru`, `Sosiogram`, `AlumniData`, `HomeVisit`,
  `Inventaris`, `EvadirBK`, `Pengaturan`).
- Seluruh fungsi backend (login, layanan/konseling, AKPD respon,
  Buku Pribadi, Anekdot, Laiseg, Buku Tamu, Jurnal Guru, Sosiogram,
  Home Visit, Inventaris, Evadir BK, RPL generator, Rapor BK).
- Kredensial admin awal (`admin / admin123` — disarankan diganti).
- Dasar hukum (Permendikbud 111/2014, POP BK Kemdikbud — masih
  berlaku untuk SMP).
- Branding kontributor *Muhammadiyah* di footer.

## Catatan

- File `Code.gs` & `index.html` sengaja diletakkan tanpa struktur
  folder agar mudah dipaste langsung ke editor Apps Script.
- Untuk integrasi `clasp`, nama file di repo sudah cocok: `Code.gs`
  & `index.html`.
