# Absensi Online ICMI Koordinator Wilayah Aceh

Absensi online Pengurus ICMI Koordinator Wilayah Aceh Periode 2026–2031.
Hanya **422 nama** dalam SK MPP ICMI Nomor 041/SKO-P/ICMI/10/2026 yang
dapat absensi — peserta memilih namanya dari daftar (tidak ada input
nama bebas), satu nama satu kali per hari (Asia/Jakarta). Yang sudah
hadir otomatis berpindah dari **Belum Absensi** ke **Sudah Absensi**;
angka Sudah / Belum / Total Keseluruhan ter-update otomatis.

Di halaman depan peserta juga melihat **Pengumuman** dan **Download
Bahan** (PDF / PowerPoint / Excel / Word) dengan tombol Download
langsung, tanpa login. Admin login dengan token untuk dashboard:
mengatur absensi (batalkan/reset), CRUD pengumuman, dan tambah/hapus
bahan.

Teknologi (semua gratis): frontend statis di **Vercel**, backend
**Google Spreadsheet + Google Apps Script**.

## Langkah pasang

### 1. Buat Spreadsheet + Apps Script
1. Buat Google Spreadsheet baru, misalnya "Absensi ICMI Aceh".
2. Menu **Extensions → Apps Script**, hapus isi editor, salin seluruh
   isi [`apps-script/Code.gs`](apps-script/Code.gs), tempel, simpan.
3. **Project Settings → Script Properties → Add script property**:
   `ADMIN_TOKEN` = token rahasia pilihan Anda (untuk login admin).
4. Kembali ke editor, pilih fungsi **`setup`**, klik **Run**, izinkan
   akses. Sheet `Peserta` (422 nama), `Kehadiran`, `Pengumuman`, dan
   `Bahan` dibuat otomatis.

### 2. Deploy Web App
1. **Deploy → New deployment → Web app**.
2. Execute as: **Me** · Who has access: **Anyone**.
3. Klik Deploy, salin **URL Web App** (berakhiran `/exec`).

### 3. Isi konfigurasi frontend
Buka [`config.js`](config.js), ganti placeholder:

```js
window.APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfyc.../exec";
```

### 4. Push ke GitHub
```bash
git add .
git commit -m "Backend Spreadsheet + Apps Script"
git push
```

### 5. Deploy ke Vercel
1. [vercel.com](https://vercel.com) → **Add New → Project** → import
   repo GitHub.
2. Framework Preset: **Other**, tanpa build command.
3. **Deploy** — alamat `*.vercel.app` dibagikan ke peserta.
   Setiap push berikutnya otomatis deploy ulang.

## Cara pakai

- **Peserta:** pindai QR umum di lokasi (atau buka alamat Vercel) →
  pilih unit → nama muncul → **✅ Hadir**, atau **👥 Diwakilkan** lalu
  isi nama yang mewakili. Pengumuman tampil di halaman depan; bahan
  diunduh dari bagian **Download Bahan** tanpa login.
- **Admin:** bagian Admin → masukkan token (`ADMIN_TOKEN`) → dashboard:
  ringkasan, batalkan/reset absensi, tambah/ubah/hapus pengumuman,
  dan bahan dengan dua cara: **Upload File** (PDF/PowerPoint/Excel/
  Word, maks 20 MB — tersimpan otomatis di Google Drive folder
  **ICMI MUBES**, dibagikan anyone-with-link) atau **Tambah via Link**
  (nama file, jenis, tautan Google Drive/URL publik), serta hapus bahan.
- **Penting setelah update Code.gs:** deploy ulang Apps Script versi
  baru agar upload aktif — **Deploy → Manage deployments → Edit
  (pensil) → Version: New version → Deploy** (URL `/exec` tetap sama),
  dan izinkan akses **Google Drive** saat diminta.
- **Rekap:** tab Rekap → pilih tanggal → lihat / unduh CSV.

## Struktur folder

```
vercel-app/
├── index.html            # aplikasi (CSS + JS inline)
├── config.js             # APPS_SCRIPT_URL (isi sendiri)
├── vercel.json           # cleanUrls
├── README.md
└── apps-script/
    └── Code.gs           # backend Apps Script + 422 peserta tertanam
```

## Catatan

- Token admin hanya di Script Properties, tidak ada di kode frontend.
- Jika `config.js` belum diisi, halaman menampilkan pesan backend
  belum terhubung.
- Logo ICMI dari `https://icmi.id/assets/img/logo.png`.
- Mengubah `Code.gs`: Deploy → Manage deployments → edit → New
  version, agar URL tetap sama.

## Jadwal Buka/Tutup Absensi + Countdown

- Admin (dashboard → **Jadwal Absensi**): atur waktu **dibuka** dan
  **ditutup** (WIB), centang **Absensi aktif**, lalu simpan.
  Kosongkan jadwal bila absensi dibuka terus; hilangkan centang aktif
  untuk menutup absensi manual kapan saja.
- Halaman utama menampilkan banner status: sebelum dibuka —
  "Absensi akan dibuka pukul 08.30 WIB" dengan **countdown**
  jam:menit:detik yang berjalan tiap detik; saat dibuka — countdown
  menuju waktu tutup; setelah ditutup/nonaktif — pesan ditutup.
  Tombol **Hadir/Diwakilkan** nonaktif di luar jadwal, dan server Apps Script
  juga menolak absensi di luar jadwal.
- Pengaturan tersimpan di sheet **Pengaturan** (kunci,nilai):
  `absensi_buka`, `absensi_tutup`, `absensi_aktif`. Belum pernah
  diatur = absensi terbuka seperti biasa.
- **Penting:** setelah update ini, deploy ulang Apps Script versi
  baru agar jadwal/countdown aktif — **Deploy → Manage deployments →
  Edit (pensil) → Version: New version → Deploy** (URL `/exec` tetap
  sama). Tanpa deploy ulang, absensi tetap berjalan seperti semula
  dan banner jadwal tidak tampil.

## Generator Sertifikat

- Admin (dashboard → Generator Sertifikat): upload template gambar
  PNG/JPG **A4 landscape (297 × 210 mm)** (maks 10 MB, tersimpan di
  Drive folder **ICMI MUBES**) atau isi link template, judul kegiatan,
  tanggal kegiatan, waktu **mulai** dan **selesai** generate, lalu
  aktifkan dan simpan. Kosongkan bagian tengah template — yang
  tergenerate di atas template hanya **nama lengkap** dan **jabatan**
  peserta sesuai data absensi (tanpa unit/status lain). Template
  portrait/bukan rasio A4 landscape diberi peringatan saat upload dan
  saat generate; template dimuat utuh (tidak dipotong) di tengah
  halaman A4 landscape.
- Peserta: bagian **Generator Sertifikat** di halaman depan. Hanya
  nama yang **sudah absensi** yang muncul dan dapat generate, dan
  hanya dalam kurun waktu yang ditentukan admin; di luar jadwal
  tombol nonaktif dengan pesan buka/tutup. Hasil selalu **A4
  landscape** (PNG 3508 × 2480 px @300 dpi) untuk diunduh atau
  di-print (`@page` A4 landscape, 297 × 210 mm).
- Pengaturan tersimpan di sheet **Sertifikat** (kunci,nilai).
- **Penting:** setelah update ini, deploy ulang Apps Script versi
  baru agar sheet/aksi sertifikat aktif — **Deploy → Manage
  deployments → Edit (pensil) → Version: New version → Deploy**
  (URL `/exec` tetap sama), dan izinkan akses Drive bila diminta.

## QR Umum Link Absensi + Opsi Hadir / Diwakilkan

- **QR hanya untuk masuk ke link absensi.** Satu QR umum yang sama
  untuk semua peserta, isinya hanya alamat situs
  `https://mubes-icmi-2026.vercel.app/`. Tidak ada QR/kode per
  peserta, tidak ada scanner panitia, dan tidak ada badge QR peserta.
- QR umum tampil sebagai kartu kecil **Pindai untuk Membuka Absensi**
  di halaman utama. Admin (dashboard → **Poster QR Link Absensi**)
  dapat print poster QR besar (judul ICMI Koordinator Wilayah Aceh,
  QR, alamat situs) untuk ditempel di lokasi acara.
- Absensi manual: peserta memilih **unit → nama muncul** (atau cari
  nama; hanya 422 nama SK), lalu memilih **✅ Hadir** (langsung
  tercatat) atau **👥 Diwakilkan** (muncul kolom **Nama yang
  mewakili** — wajib diisi — lalu tombol **Simpan**). Sudah tercatat
  → tampil status sebelumnya; di luar jadwal tombol nonaktif dan
  server menolak.
- Status + nama pewakil tersimpan di sheet **Kehadiran** (kolom
  `status`, `pewakil`; data lama tanpa status dianggap Hadir) dan tampil
  di daftar Sudah, rekap, laporan print, dan CSV admin sebagai
  **"Diwakilkan oleh <nama>"**. Angka halaman utama menampilkan
  Sudah/Belum/Total plus rincian "Hadir X · Diwakilkan Y".
- Server menolak status selain Hadir/Diwakilkan dan Diwakilkan tanpa
  nama pewakil. Peserta Diwakilkan tetap tercatat absensi dan dapat
  generate sertifikat.
- **Penting:** setelah update ini, deploy ulang Apps Script versi baru
  agar penghapusan aksi QR per peserta aktif di backend — **Deploy →
  Manage deployments → Edit (pensil) → Version: New version → Deploy**
  (URL `/exec` tetap sama).

## Real-Time & Cepat Saat Bersamaan

- Halaman polling endpoint ringkas `action=ringkas` tiap 5 detik (hanya saat tab terlihat; berhenti saat tersembunyi, backoff saat koneksi putus). Respons ringkas ±0,5–2 KB vs state penuh ±86 KB, jadi angka/daftar/status/countdown/pengumuman/bahan/sertifikat terupdate tanpa refresh. Indikator "● Terhubung · diperbarui … WIB" tampil di bawah angka.
- Tombol Hadir/Diwakilkan optimistis: tampilan langsung berubah, konfirmasi server menyusul; gagal/dobel dikembalikan dengan pesan. Klik dobel dicegah.
- Server: peserta & pengaturan di-cache 5 menit (invalidasi otomatis saat admin mengubah), lock anti-dobel hanya untuk aksi tulis cepat (upload Drive tidak memblokir absensi), absen menulis satu baris.
- Wajib deploy ulang Apps Script versi baru (paste Code.gs → Deploy → Manage deployments → Edit → New version) agar endpoint ringkas aktif. Frontend lama/backend lama tetap jalan (polling gagal diam-diam dengan backoff) sampai deploy ulang.

## Kartu Peserta (Tanda Bukti Kehadiran)

- Peserta yang sudah absensi (Hadir/Diwakilkan) dapat **Download Kartu
  Peserta**: panel kartu muncul setelah absensi berhasil, dan tombol
  **🪪 Kartu Peserta** ada di daftar **Sudah Absensi**. Nama yang belum
  absensi tidak dapat download kartu.
- Kartu PNG 1080×1350 desain emerald-emas, logo resmi ICMI di bagian
  atas, berisi nama, jabatan, unit, kegiatan MUKERWIL I ICMI Orwil
  Aceh, Banda Aceh 29 Desember 2026, status Hadir/Diwakilkan (beserta
  nama pewakil), waktu absensi, dan QR link situs.
- Setiap download tercatat di sheet **KartuPeserta**
  (peserta_id, nama, jabatan, unit, status, pewakil, waktu_absensi,
  waktu_download, jumlah_download) lewat aksi `catatKartu`; data kartu
  diambil server dari Peserta + Kehadiran, bukan kiriman client.
- Admin: dashboard → **🪪 Kartu Peserta Tersimpan** → cari nama →
  **Download Ulang** (render sama persis dari data tersimpan) dan lihat
  jumlah download. Daftar/download ulang khusus admin (token, aksi
  `daftarKartu`).
- Wajib paste `Code.gs` terbaru + deploy Apps Script versi baru agar
  pencatatan/daftar kartu aktif. Sebelum itu kartu tetap bisa
  didownload peserta; pencatatan gagal diam-diam dengan catatan kecil.

## Konfirmasi Kehadiran

- Tab bawah **✅ Konfirmasi** (5 tab: Absensi, Bahan, Sertifikat,
  Pengumuman, Konfirmasi). Peserta memilih unit → nama muncul (hanya
  daftar SK) → **✅ Konfirmasi Hadir**, sekali per peserta (anti-dobel
  di server).
- Angka real-time **Sudah Konfirmasi / Belum Konfirmasi / Total**;
  daftar nama yang sudah konfirmasi (nama, jabatan/unit, tanggal +
  waktu WIB) dan sisa yang belum konfirmasi dapat dilihat dan dicari
  peserta.
- Konfirmasi terpisah dari absensi hari-H: tidak mengubah angka
  absensi, kartu peserta, maupun sertifikat.
- Tersimpan di sheet **Konfirmasi** (peserta_id, tanggal, waktu) lewat
  aksi `konfirmasi`; `state` dan `ringkas` memuat ringkasan + daftar
  konfirmasi. Sheet dibuat otomatis saat pertama dipakai.
- Admin (login): ringkasan + **Reset Semua Konfirmasi Kehadiran** di
  dashboard, dan **Batalkan Konfirmasi** per peserta di daftar Sudah
  Konfirmasi (aksi `konfirmasi_reset` / `konfirmasi_batalkan`, token).
- Wajib paste `Code.gs` terbaru + deploy Apps Script versi baru
  (Deploy → Manage deployments → Edit → New version) agar menu
  konfirmasi aktif. Sebelum itu tab tampil dengan catatan menunggu
  backend terbaru dan tombol konfirmasi nonaktif.
