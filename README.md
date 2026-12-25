# Absensi Online ICMI Koordinator Wilayah Aceh

Absensi online Pengurus ICMI Koordinator Wilayah Aceh Periode 2026–2031.
Hanya **421 nama** yang terdaftar dalam SK MPP ICMI Nomor
041/SKO-P/ICMI/10/2026 yang dapat melakukan absensi — peserta memilih
namanya dari daftar (tidak ada input nama bebas). Peserta yang sudah
hadir otomatis berpindah dari daftar **Belum Absensi** ke **Sudah
Absensi**, dan angka Sudah / Belum / Total Keseluruhan ter-update
otomatis. Satu nama hanya bisa absensi satu kali per hari
(zona waktu Asia/Jakarta).

Teknologi: halaman statis (`index.html`) + Supabase (database) +
Vercel (hosting). Semuanya bisa memakai paket gratis.

## Langkah deploy

### 1. Buat proyek Supabase
1. Buka [supabase.com](https://supabase.com), masuk, klik **New project**.
2. Beri nama, misalnya `absensi-icmi-aceh`, pilih region terdekat
   (Singapore), buat kata sandi database, lalu tunggu proyek siap.

### 2. Buat tabel dan aturan keamanan
1. Di dashboard Supabase, buka menu **SQL Editor** → **New query**.
2. Salin seluruh isi [`supabase/schema_supabase.sql`](supabase/schema_supabase.sql),
   tempel, lalu klik **Run**.
   Ini membuat tabel `peserta` dan `kehadiran` beserta Row Level
   Security: publik hanya bisa membaca daftar peserta dan mencatat
   kehadiran peserta yang terdaftar; daftar nama tidak bisa diubah
   dari halaman absensi.

### 3. Impor 421 peserta
1. Buka menu **Table Editor** → tabel **`peserta`** → **Insert** →
   **Import data from CSV**.
2. Pilih file [`supabase/peserta_supabase.csv`](supabase/peserta_supabase.csv)
   (kolom `id,nama,jabatan,unit`, 421 baris) lalu impor.
3. Pastikan jumlah baris tabel `peserta` adalah **421**.

### 4. Isi konfigurasi
1. Di Supabase buka **Project Settings → API**.
2. Salin **Project URL** dan **anon public key**.
3. Buka [`config.js`](config.js) dan ganti placeholder-nya:

   ```js
   window.SUPABASE_URL = "https://xxxxxxxx.supabase.co";
   window.SUPABASE_ANON_KEY = "eyJ..."; // anon public key
   ```

   Anon key aman ditaruh di kode halaman karena aksesnya dibatasi
   Row Level Security. **Jangan pernah** menaruh `service_role` key
   di file ini atau di repo.

### 5. Push ke GitHub
```bash
git init
git add .
git commit -m "Absensi Online ICMI Koordinator Wilayah Aceh"
git branch -M main
git remote add origin https://github.com/USERNAME/absensi-icmi-aceh.git
git push -u origin main
```

### 6. Deploy ke Vercel
1. Buka [vercel.com](https://vercel.com), masuk dengan akun GitHub.
2. Klik **Add New → Project**, pilih (import) repo
   `absensi-icmi-aceh`.
3. Framework Preset: **Other**. Build Command dan Output Directory
   dikosongkan saja (situs statis, `vercel.json` sudah mengatur
   `cleanUrls`).
4. Klik **Deploy**. Setelah selesai, Vercel memberi alamat publik,
   misalnya `https://absensi-icmi-aceh.vercel.app` — alamat inilah
   yang dibagikan ke peserta.

Setiap `git push` berikutnya ke branch `main` akan otomatis
men-deploy ulang di Vercel.

## Cara pakai

- **Peserta:** buka alamat Vercel → ketik nama (atau filter unit) →
  pilih nama dari daftar → tekan **Hadir**. Jam kehadiran (WIB)
  tercatat dan nama berpindah ke daftar Sudah Absensi.
- **Pengelola:** angka Sudah / Belum / Total terlihat di halaman
  utama; bagian **Rekap** bisa memilih tanggal dan mengunduh rekap
  CSV (semua 421 peserta beserta status dan jam hadirnya).

## Struktur folder

```
vercel-app/
├── index.html                  # aplikasi absensi (CSS + JS inline)
├── config.js                   # SUPABASE_URL + SUPABASE_ANON_KEY (isi sendiri)
├── vercel.json                 # konfigurasi Vercel (cleanUrls)
├── .gitignore
├── README.md
└── supabase/
    ├── schema_supabase.sql     # tabel + Row Level Security (jalankan di SQL Editor)
    └── peserta_supabase.csv    # 421 peserta dari SK (impor ke tabel peserta)
```

## Catatan

- Jika `config.js` belum diisi, halaman menampilkan pesan bahwa
  backend belum terhubung (tidak error).
- Logo ICMI dimuat dari `https://icmi.id/assets/img/logo.png`.
- Daftar peserta hanya bisa diubah pemilik lewat dashboard Supabase
  (Table Editor), bukan dari halaman absensi.
