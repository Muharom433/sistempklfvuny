-- Migrasi dari schema `public` ke schema terpisah `login` & `pkl` di db1
-- Jalankan SQL ini di SQL Editor Supabase Anda.
-- Setelah selesai, buka Supabase Dashboard -> Settings -> API -> Exposed schemas,
-- lalu tambahkan `login` dan `pkl` (selain `public`).

CREATE SCHEMA IF NOT EXISTS login;
CREATE SCHEMA IF NOT EXISTS pkl;

-- 1. Buat struktur tabel di `login` & `pkl`
CREATE TABLE IF NOT EXISTS login.users (
  nim VARCHAR PRIMARY KEY,
  name VARCHAR NOT NULL,
  email VARCHAR NOT NULL,
  role VARCHAR NOT NULL,
  password VARCHAR NOT NULL,
  periode NUMERIC,
  tanggalMulai VARCHAR,
  tanggalSelesai VARCHAR,
  nomorSurat VARCHAR
);

CREATE TABLE IF NOT EXISTS pkl.jobdesks (
  roleName VARCHAR PRIMARY KEY,
  description TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS pkl.master_tasks (
  id VARCHAR PRIMARY KEY,
  title VARCHAR NOT NULL,
  category VARCHAR,
  description TEXT,
  points JSONB,
  workType VARCHAR NOT NULL,
  targetRole VARCHAR NOT NULL
);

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

CREATE TABLE IF NOT EXISTS pkl.categories (
  name VARCHAR PRIMARY KEY
);

CREATE TABLE IF NOT EXISTS pkl.app_state (
  id VARCHAR PRIMARY KEY,
  data JSONB NOT NULL
);

-- 2. Salin data lama dari schema `public` (jika tabel lama tersedia)
DO $$
BEGIN
  IF to_regclass('public.users') IS NOT NULL THEN
    INSERT INTO login.users (nim, name, email, role, password, periode, tanggalMulai, tanggalSelesai, nomorSurat)
    SELECT u.nim, u.name, u.email, u.role, u.password, u.periode::NUMERIC, u.tanggalMulai, u.tanggalSelesai,
           COALESCE(to_jsonb(u)->>'nomorsurat', to_jsonb(u)->>'nomorSurat', '')
    FROM public.users u
    ON CONFLICT (nim) DO NOTHING;
  END IF;

  IF to_regclass('public.jobdesks') IS NOT NULL THEN
    INSERT INTO pkl.jobdesks (roleName, description)
    SELECT roleName, description FROM public.jobdesks
    ON CONFLICT (roleName) DO NOTHING;
  END IF;

  IF to_regclass('public.master_tasks') IS NOT NULL THEN
    INSERT INTO pkl.master_tasks (id, title, category, description, points, workType, targetRole)
    SELECT m.id, m.title, to_jsonb(m)->>'category', m.description, m.points, m.workType, m.targetRole
    FROM public.master_tasks m
    ON CONFLICT (id) DO NOTHING;
  END IF;

  IF to_regclass('public.tasks') IS NOT NULL THEN
    INSERT INTO pkl.tasks (id, masterId, assignedNim, taskName, category, dateAssigned, status, progress, pointstotal, checkedcount, percentage, completedDesc, completedDate, googleDocUrl, points)
    SELECT t.id, t.masterId, t.assignedNim, t.taskName, to_jsonb(t)->>'category', t.dateAssigned, t.status, t.progress,
           COALESCE((to_jsonb(t)->>'pointstotal')::INTEGER, 0),
           COALESCE((to_jsonb(t)->>'checkedcount')::INTEGER, 0),
           COALESCE((to_jsonb(t)->>'percentage')::INTEGER, 0),
           t.completedDesc, t.completedDate, t.googleDocUrl, t.points
    FROM public.tasks t
    ON CONFLICT (id) DO NOTHING;
  END IF;

  IF to_regclass('public.logbooks') IS NOT NULL THEN
    INSERT INTO pkl.logbooks (logbookId, taskId, nim, taskName, category, date, workDescription, hoursSpent, grade, gradeNote, googleDocUrl)
    SELECT l.logbookId, l.taskId, l.nim, l.taskName, to_jsonb(l)->>'category', l.date, l.workDescription, l.hoursSpent, l.grade, l.gradeNote, l.googleDocUrl
    FROM public.logbooks l
    ON CONFLICT (logbookId) DO NOTHING;
  END IF;

  IF to_regclass('public.categories') IS NOT NULL THEN
    INSERT INTO pkl.categories (name)
    SELECT name FROM public.categories
    ON CONFLICT (name) DO NOTHING;
  END IF;

  IF to_regclass('public.app_state') IS NOT NULL THEN
    INSERT INTO pkl.app_state (id, data)
    SELECT id, data FROM public.app_state
    ON CONFLICT (id) DO NOTHING;
  END IF;
END $$;

-- 3. Hak akses & RLS untuk schema `login` dan `pkl`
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
