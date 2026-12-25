-- Absensi Online ICMI Koordinator Wilayah Aceh
-- Jalankan di Supabase SQL Editor, lalu impor peserta_supabase.csv ke tabel peserta.

create table if not exists public.peserta (
  id bigint primary key,
  nama text not null,
  jabatan text not null,
  unit text not null
);

create table if not exists public.kehadiran (
  id bigint generated always as identity primary key,
  peserta_id bigint not null references public.peserta(id),
  tanggal date not null default (now() at time zone 'Asia/Jakarta')::date,
  waktu_hadir timestamptz not null default now(),
  unique (peserta_id, tanggal)
);

alter table public.peserta enable row level security;
alter table public.kehadiran enable row level security;

-- Publik hanya boleh membaca daftar peserta (untuk memilih nama).
create policy "peserta dibaca publik"
  on public.peserta for select
  to anon, authenticated
  using (true);

-- Publik boleh membaca kehadiran (angka sudah/belum absensi).
create policy "kehadiran dibaca publik"
  on public.kehadiran for select
  to anon, authenticated
  using (true);

-- Publik hanya boleh mencatat kehadiran peserta yang ada di daftar SK.
-- Unique(peserta_id, tanggal) mencegah absensi dobel di hari yang sama.
create policy "absensi hanya peserta terdaftar"
  on public.kehadiran for insert
  to anon, authenticated
  with check (exists (select 1 from public.peserta p where p.id = peserta_id));

-- Tidak ada policy insert/update/delete untuk peserta:
-- daftar 421 nama hanya bisa diubah pemilik lewat dashboard/service role.

-- Rekap harian
create or replace view public.rekap_harian as
select
  (now() at time zone 'Asia/Jakarta')::date as tanggal,
  (select count(*) from public.kehadiran k
     where k.tanggal = (now() at time zone 'Asia/Jakarta')::date) as sudah_absensi,
  (select count(*) from public.peserta) -
  (select count(*) from public.kehadiran k
     where k.tanggal = (now() at time zone 'Asia/Jakarta')::date) as belum_absensi,
  (select count(*) from public.peserta) as total;
