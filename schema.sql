PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS users (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  username TEXT UNIQUE NOT NULL,
  display_name TEXT NOT NULL,
  role TEXT NOT NULL DEFAULT 'atendente',
  active INTEGER NOT NULL DEFAULT 1,
  last_used_at TIMESTAMP,
  created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS attendances (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  deceased_name TEXT NOT NULL,
  deceased_cpf TEXT,
  deceased_rg TEXT,
  birth_date DATE,
  age INTEGER,
  death_date DATE NOT NULL,
  death_place TEXT,
  death_time TIME,
  family_name TEXT NOT NULL,
  family_cpf TEXT,
  family_rg TEXT,
  family_phone TEXT,
  family_address TEXT,
  deceased_address TEXT,
  wake_place TEXT,
  wake_time TEXT,
  burial_place TEXT,
  casket TEXT,
  ornamentation TEXT,
  wreath TEXT,
  staff TEXT,
  import_source TEXT,
  total_value NUMERIC NOT NULL DEFAULT 0,
  installments INTEGER NOT NULL DEFAULT 1,
  notes TEXT,
  created_by TEXT,
  updated_by TEXT,
  last_modified_by TEXT,
  created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  last_modified_at TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_attendances_name ON attendances (LOWER(deceased_name));
CREATE INDEX IF NOT EXISTS idx_attendances_death_date ON attendances (death_date);

CREATE TABLE IF NOT EXISTS payments (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  attendance_id INTEGER NOT NULL,
  installment_number INTEGER NOT NULL,
  amount NUMERIC NOT NULL,
  receipt_number TEXT NOT NULL,
  paid_at DATE NOT NULL DEFAULT CURRENT_DATE,
  registered_by TEXT,
  note TEXT,
  created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  UNIQUE(attendance_id, installment_number),
  FOREIGN KEY(attendance_id) REFERENCES attendances(id) ON DELETE CASCADE
);

CREATE TABLE IF NOT EXISTS audit_log (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  attendance_id INTEGER,
  action TEXT NOT NULL,
  details TEXT,
  username TEXT,
  created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  FOREIGN KEY(attendance_id) REFERENCES attendances(id) ON DELETE SET NULL
);

CREATE TABLE IF NOT EXISTS excel_imports (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  file_name TEXT NOT NULL,
  attendance_id INTEGER,
  status TEXT NOT NULL,
  message TEXT,
  imported_by TEXT,
  imported_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  FOREIGN KEY(attendance_id) REFERENCES attendances(id) ON DELETE SET NULL
);

CREATE INDEX IF NOT EXISTS idx_excel_imports_file ON excel_imports(file_name);

-- Crematório Pet — exclusivo da Caminhos de Luz.
-- Mesmo quando este schema existe no banco da Machado, a interface da Machado
-- nunca expõe nem consulta estas tabelas.
CREATE TABLE IF NOT EXISTS pet_attendances (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  pet_name TEXT NOT NULL,
  species TEXT,
  breed TEXT,
  service_date DATE NOT NULL DEFAULT CURRENT_DATE,
  responsible_name TEXT NOT NULL,
  responsible_phone TEXT,
  total_value NUMERIC NOT NULL DEFAULT 0,
  installments INTEGER NOT NULL DEFAULT 1,
  notes TEXT,
  created_by TEXT,
  updated_by TEXT,
  created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_pet_attendances_name ON pet_attendances (LOWER(pet_name));
CREATE INDEX IF NOT EXISTS idx_pet_attendances_date ON pet_attendances (service_date);

CREATE TABLE IF NOT EXISTS pet_payments (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  pet_attendance_id INTEGER NOT NULL,
  installment_number INTEGER NOT NULL,
  amount NUMERIC NOT NULL,
  receipt_number TEXT NOT NULL,
  paid_at DATE NOT NULL DEFAULT CURRENT_DATE,
  registered_by TEXT,
  note TEXT,
  created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  UNIQUE(pet_attendance_id, installment_number),
  FOREIGN KEY(pet_attendance_id) REFERENCES pet_attendances(id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_pet_payments_attendance ON pet_payments(pet_attendance_id);

