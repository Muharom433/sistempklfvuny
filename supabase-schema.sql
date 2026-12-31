-- Supabase SQL Schema for FV-UNY Logbook App (Split Schema: login & pkl di db1)
-- Jalankan kode SQL ini di SQL Editor Supabase Anda, lalu expose schema "login" dan "pkl"
-- di Supabase Dashboard -> Settings -> API -> Exposed schemas.

CREATE SCHEMA IF NOT EXISTS login;
CREATE SCHEMA IF NOT EXISTS pkl;

-- ============================================================
-- A. SCHEMA LOGIN (Data Akun & Autentikasi Terpisah)
-- ============================================================
CREATE TABLE IF NOT EXISTS login.users (
  nim VARCHAR PRIMARY KEY,
  name VARCHAR NOT NULL,
  email VARCHAR NOT NULL,
  role VARCHAR NOT NULL, -- 'Anggota', 'Ketua', 'PIC', atau custom
  password VARCHAR NOT NULL,
  periode NUMERIC,
  tanggalMulai VARCHAR,
  tanggalSelesai VARCHAR,
  nomorSurat VARCHAR
);

-- ============================================================
-- B. SCHEMA PKL (Data Operasional PKL di db1)
-- Catatan: Tidak memakai FOREIGN KEY lintas-schema ke login.users
-- agar DB Login dan DB PKL tetap independen jika kelak dipindah ke project berbeda.
-- ============================================================

-- 1. Table jobdesks (Peran & Deskripsi Kerja / Bank Peran)
CREATE TABLE IF NOT EXISTS pkl.jobdesks (
  roleName VARCHAR PRIMARY KEY,
  description TEXT NOT NULL
);

-- 2. Table master_tasks (Bank Tugas Pokok)
CREATE TABLE IF NOT EXISTS pkl.master_tasks (
  id VARCHAR PRIMARY KEY,
  title VARCHAR NOT NULL,
  category VARCHAR,
  description TEXT,
  points JSONB,
  workType VARCHAR NOT NULL,
  targetRole VARCHAR NOT NULL
);

-- 3. Table tasks (Penugasan ke Mahasiswa)
CREATE TABLE IF NOT EXISTS pkl.tasks (
  id VARCHAR PRIMARY KEY,
  masterId VARCHAR REFERENCES pkl.master_tasks(id) ON DELETE CASCADE,
  assignedNim VARCHAR NOT NULL,
  taskName VARCHAR NOT NULL,
  category VARCHAR,
  dateAssigned VARCHAR NOT NULL,
  status VARCHAR NOT NULL,
  progress INTEGER DEFAULT 0,
  pointstotal INTEGER DEFAULT 0,
  checkedcount INTEGER DEFAULT 0,
  percentage INTEGER DEFAULT 0,
  completedDesc TEXT,
  completedDate VARCHAR,
  googleDocUrl VARCHAR,
  points JSONB
);

-- 4. Table logbooks (Catatan Harian Pekerjaan)
CREATE TABLE IF NOT EXISTS pkl.logbooks (
  logbookId VARCHAR PRIMARY KEY,
  taskId VARCHAR REFERENCES pkl.tasks(id) ON DELETE CASCADE,
  nim VARCHAR NOT NULL,
  taskName VARCHAR NOT NULL,
  category VARCHAR,
  date VARCHAR NOT NULL,
  workDescription TEXT NOT NULL,
  hoursSpent INTEGER NOT NULL,
  grade VARCHAR,
  gradeNote TEXT,
  googleDocUrl VARCHAR
);

-- 5. Table categories (Kategori Kegiatan Tambahan)
CREATE TABLE IF NOT EXISTS pkl.categories (
  name VARCHAR PRIMARY KEY
);

-- 6. Table app_state (Sinkronisasi Cepat JSON)
CREATE TABLE IF NOT EXISTS pkl.app_state (
  id VARCHAR PRIMARY KEY,
  data JSONB NOT NULL
);

-- ============================================================
-- C. PERMISSIONS & RLS POLICIES
-- ============================================================
GRANT USAGE ON SCHEMA login, pkl TO anon, authenticated, service_role;
GRANT ALL ON ALL TABLES IN SCHEMA login, pkl TO anon, authenticated, service_role;
GRANT ALL ON ALL SEQUENCES IN SCHEMA login, pkl TO anon, authenticated, service_role;
ALTER DEFAULT PRIVILEGES IN SCHEMA login GRANT ALL ON TABLES TO anon, authenticated, service_role;
ALTER DEFAULT PRIVILEGES IN SCHEMA pkl GRANT ALL ON TABLES TO anon, authenticated, service_role;

ALTER TABLE login.users ENABLE ROW LEVEL SECURITY;
ALTER TABLE pkl.jobdesks ENABLE ROW LEVEL SECURITY;
ALTER TABLE pkl.master_tasks ENABLE ROW LEVEL SECURITY;
ALTER TABLE pkl.tasks ENABLE ROW LEVEL SECURITY;
ALTER TABLE pkl.logbooks ENABLE ROW LEVEL SECURITY;
ALTER TABLE pkl.categories ENABLE ROW LEVEL SECURITY;
ALTER TABLE pkl.app_state ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "Enable all for anon (users)" ON login.users;
CREATE POLICY "Enable all for anon (users)" ON login.users FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "Enable all for anon (jobdesks)" ON pkl.jobdesks;
CREATE POLICY "Enable all for anon (jobdesks)" ON pkl.jobdesks FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "Enable all for anon (master_tasks)" ON pkl.master_tasks;
CREATE POLICY "Enable all for anon (master_tasks)" ON pkl.master_tasks FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "Enable all for anon (tasks)" ON pkl.tasks;
CREATE POLICY "Enable all for anon (tasks)" ON pkl.tasks FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "Enable all for anon (logbooks)" ON pkl.logbooks;
CREATE POLICY "Enable all for anon (logbooks)" ON pkl.logbooks FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "Enable all for anon (categories)" ON pkl.categories;
CREATE POLICY "Enable all for anon (categories)" ON pkl.categories FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "Enable all for anon (app_state)" ON pkl.app_state;
CREATE POLICY "Enable all for anon (app_state)" ON pkl.app_state FOR ALL USING (true) WITH CHECK (true);
