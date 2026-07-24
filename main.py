import json
import os
import re
import shutil
import sqlite3
import sys
import unicodedata
from contextlib import contextmanager
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from pdf_reports import build_human_pdf, build_pet_pdf

try:
    from supabase import create_client
except Exception:
    create_client = None

from PySide6.QtCore import QDate, QSize, QTimer, Qt, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QFont, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QAbstractSpinBox,
    QApplication,
    QCalendarWidget,
    QCheckBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QTimeEdit,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QStyle,
)

APP_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
USER_DIR = Path(os.getenv("APPDATA", Path.home())) / "GestaoFunerarias"
USER_DIR.mkdir(parents=True, exist_ok=True)
CONFIG_FILE = USER_DIR / "config.json"
DEFAULT_CONFIG = APP_DIR / "config.json"
SCHEMA_FILE = APP_DIR / "schema.sql"
ASSETS_DIR = APP_DIR / "assets"
COMPANY_ASSETS = {
    "machado": "machado_logo.png",
    "caminhos": "caminhos_logo.png",
}
APP_ICON_FILES = ["app.ico", "app_icon.png"]

# Perfis ficam em um banco compartilhado. Cada empresa usa seu próprio banco,
# garantindo que atendimentos da Machado e Caminhos de Luz nunca se misturem.
PROFILE_DB_FILE = USER_DIR / "perfis.db"
MACHADO_DB_FILE = USER_DIR / "funeraria_machado.db"
CAMINHOS_DB_FILE = USER_DIR / "caminhos_de_luz.db"
DB_FILE = MACHADO_DB_FILE

BACKUP_ROOT = USER_DIR / "Backups"
MACHADO_BACKUP_DIR = BACKUP_ROOT / "Funeraria Machado"
CAMINHOS_BACKUP_DIR = BACKUP_ROOT / "Caminhos de Luz"
for _folder in (BACKUP_ROOT, MACHADO_BACKUP_DIR, CAMINHOS_BACKUP_DIR):
    _folder.mkdir(parents=True, exist_ok=True)

IMPORT_ROOT = USER_DIR / "Importar Excel"
IMPORT_PENDING_DIR = IMPORT_ROOT / "Aguardando"
IMPORT_DONE_DIR = IMPORT_ROOT / "Importados"
IMPORT_ERROR_DIR = IMPORT_ROOT / "Com Erro"
for _folder in (IMPORT_ROOT, IMPORT_PENDING_DIR, IMPORT_DONE_DIR, IMPORT_ERROR_DIR):
    _folder.mkdir(parents=True, exist_ok=True)

PDF_ROOT = USER_DIR / "PDFs"
PDF_ROOT.mkdir(parents=True, exist_ok=True)

# O novo Supabase será configurado na etapa final. Nesta versão, a aplicação
# trabalha somente com SQLite local para facilitar a validação das telas e fluxos.
SUPABASE_URL_DEFAULT = ""
SUPABASE_KEY_DEFAULT = ""

MONTHS = [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
]


def brl(value):
    value = Decimal(value or 0)
    text = f"{value:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return f"R$ {text}"


def load_config():
    if not CONFIG_FILE.exists():
        if DEFAULT_CONFIG.exists():
            CONFIG_FILE.write_text(DEFAULT_CONFIG.read_text(encoding="utf-8"), encoding="utf-8")
        else:
            CONFIG_FILE.write_text("{}", encoding="utf-8")
    return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))


def save_config(cfg):
    CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def load_app_icon():
    for name in APP_ICON_FILES:
        asset_path = ASSETS_DIR / name
        if asset_path.exists():
            icon = QIcon(str(asset_path))
            if not icon.isNull():
                return icon
    return make_m_icon(64)


def load_company_asset_pixmap(company, size=64):
    asset_name = COMPANY_ASSETS.get(company)
    if not asset_name:
        return None
    asset_path = ASSETS_DIR / asset_name
    if not asset_path.exists():
        return None
    pix = QPixmap(str(asset_path))
    if pix.isNull():
        return None
    return pix.scaled(size, size, Qt.KeepAspectRatio, Qt.SmoothTransformation)


def make_m_icon(size=64):
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("#086cf0"))
    p.drawRoundedRect(2, 2, size - 4, size - 4, 14, 14)
    p.setPen(QPen(QColor("#ffffff")))
    font = QFont("Segoe UI", int(size * 0.44), QFont.Bold)
    p.setFont(font)
    p.drawText(pix.rect(), Qt.AlignCenter, "M")
    p.end()
    return QIcon(pix)


def make_company_icon(company, size=64):
    company = company or "machado"
    pix = load_company_asset_pixmap(company, size)
    if pix is not None:
        return QIcon(pix)
    if company == "caminhos":
        pix = QPixmap(size, size)
        pix.fill(Qt.transparent)
        p = QPainter(pix)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(QColor("#c9ad95"), 1))
        p.setBrush(QColor("#b89a80"))
        p.drawRoundedRect(2, 2, size - 4, size - 4, 16, 16)
        p.setPen(QColor("#fffdf9"))
        font = QFont("Segoe UI Semibold", max(12, int(size * 0.28)), QFont.Bold)
        p.setFont(font)
        p.drawText(pix.rect(), Qt.AlignCenter, "CL")
        p.end()
        return QIcon(pix)
    return make_m_icon(size)


def parse_br_date(value):
    raw = (value or "").strip()
    if not raw:
        return None
    qd = QDate.fromString(raw, "dd/MM/yyyy")
    if qd.isValid():
        return qd
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 8:
        qd = QDate(int(digits[4:8]), int(digits[2:4]), int(digits[0:2]))
        if qd.isValid():
            return qd
    return None


def tint_icon(icon, color="#d7e7ff", size=18):
    pix = icon.pixmap(size, size)
    if pix.isNull():
        return icon
    result = QPixmap(pix.size())
    result.fill(Qt.transparent)
    painter = QPainter(result)
    painter.drawPixmap(0, 0, pix)
    painter.setCompositionMode(QPainter.CompositionMode_SourceIn)
    painter.fillRect(result.rect(), QColor(color))
    painter.end()
    return QIcon(result)


def make_glyph_icon(glyph, fg="#d7e7ff", bg="#0c2742", border="#18466d", size=20):
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(QPen(QColor(border), 1))
    p.setBrush(QColor(bg))
    p.drawRoundedRect(1, 1, size - 2, size - 2, 6, 6)
    p.setPen(QColor(fg))
    font = QFont("Segoe UI Symbol", max(8, int(size * 0.48)))
    font.setBold(True)
    p.setFont(font)
    p.drawText(pix.rect(), Qt.AlignCenter, glyph)
    p.end()
    return QIcon(pix)


def make_action_icon(glyph, fg="#cfe5ff", bg="#0b2641", border="#204b72", size=18):
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(QPen(QColor(border), 1))
    p.setBrush(QColor(bg))
    p.drawEllipse(1, 1, size - 2, size - 2)
    p.setPen(QColor(fg))
    font = QFont("Segoe UI Symbol", max(8, int(size * 0.45)))
    font.setBold(True)
    p.setFont(font)
    p.drawText(pix.rect(), Qt.AlignCenter, glyph)
    p.end()
    return QIcon(pix)


def make_profile_icon(name, size=44):
    initial = (name or "?").strip()[:1].upper() or "?"
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(QPen(QColor("#2a86f7"), 1))
    p.setBrush(QColor("#0b65d8"))
    p.drawEllipse(2, 2, size - 4, size - 4)
    p.setPen(QColor("#ffffff"))
    font = QFont("Segoe UI", int(size * 0.40), QFont.Bold)
    p.setFont(font)
    p.drawText(pix.rect(), Qt.AlignCenter, initial)
    p.end()
    return QIcon(pix)


class FriendlyDateEdit(QLineEdit):
    """Campo de data simples: o usuário digita normalmente e o app interpreta a data."""

    dateChanged = Signal(QDate)

    def __init__(self, placeholder="dd/mm/aaaa", parent=None):
        super().__init__(parent)
        self._minimum_date = QDate(1800, 1, 1)
        self.setPlaceholderText(placeholder)
        self.setClearButtonEnabled(True)
        self.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self.setMaxLength(10)
        self.textChanged.connect(self._on_text_changed)
        self.editingFinished.connect(self._normalize)

    def minimumDate(self):
        return self._minimum_date

    def date(self):
        qd = parse_br_date(self.text())
        if qd and qd >= self._minimum_date:
            return qd
        return self._minimum_date

    def setDate(self, qdate):
        if not qdate or not qdate.isValid() or qdate <= self._minimum_date:
            self.clear()
            return
        text = qdate.toString("dd/MM/yyyy")
        if self.text() != text:
            self.setText(text)

    def lineEdit(self):
        # Mantém compatibilidade com o restante do formulário.
        return self

    def _on_text_changed(self, value):
        qd = parse_br_date(value)
        if qd and qd >= self._minimum_date:
            self.dateChanged.emit(qd)
        elif not value.strip():
            self.dateChanged.emit(self._minimum_date)

    def _normalize(self):
        raw = self.text().strip()
        if not raw:
            return
        qd = parse_br_date(raw)
        if qd and qd >= self._minimum_date:
            self.setText(qd.toString("dd/MM/yyyy"))


def typed_date_edit(placeholder="dd/mm/aaaa"):
    return FriendlyDateEdit(placeholder)



class CloudSync:
    TABLES = ("users", "attendances", "payments", "audit_log", "excel_imports")

    def __init__(self, config):
        self.config = config
        self.url = (config.get("supabase_url") or SUPABASE_URL_DEFAULT).strip()
        self.key = (config.get("supabase_key") or SUPABASE_KEY_DEFAULT).strip()
        self.client = None
        self.user = None
        self.online = False
        self.last_error = ""
        if create_client is not None and self.url and self.key:
            self.client = create_client(self.url, self.key)

    @property
    def authenticated(self):
        return bool(self.client and self.user)

    @staticmethod
    def _json_value(value):
        if isinstance(value, Decimal):
            return str(value)
        if isinstance(value, (datetime, date, time)):
            return value.isoformat()
        if isinstance(value, bool):
            return value
        return value

    def _payload(self, data):
        payload = {}
        for key, value in data.items():
            if key == "active" and value is not None:
                value = bool(value)
            payload[key] = self._json_value(value)
        return payload

    def sign_in(self, email, password):
        if create_client is None:
            raise RuntimeError("A biblioteca 'supabase' não está instalada. Execute o build_exe.bat atualizado ou pip install supabase.")
        if not self.client:
            self.client = create_client(self.url, self.key)
        response = self.client.auth.sign_in_with_password({"email": email.strip(), "password": password})
        self.user = getattr(response, "user", None)
        if not self.user:
            raise RuntimeError("O Supabase não retornou um usuário autenticado.")
        self.online = True
        self.last_error = ""
        return self.user

    def sign_out(self):
        if self.client:
            try:
                self.client.auth.sign_out()
            except Exception:
                pass
        self.user = None
        self.online = False

    def fetch_table(self, table, page_size=1000):
        if not self.authenticated:
            raise RuntimeError("Sessão do Supabase não autenticada.")
        rows = []
        start = 0
        while True:
            response = self.client.table(table).select("*").order("id").range(start, start + page_size - 1).execute()
            batch = list(response.data or [])
            rows.extend(batch)
            if len(batch) < page_size:
                break
            start += page_size
        self.online = True
        self.last_error = ""
        return rows

    def has_remote_data(self):
        if not self.authenticated:
            return False
        for table in ("attendances", "users", "payments"):
            response = self.client.table(table).select("id").limit(1).execute()
            if response.data:
                return True
        return False

    def insert_row(self, table, payload, ignore_conflict=False):
        if not self.authenticated:
            raise RuntimeError("Sem conexão autenticada com o Supabase.")
        payload = self._payload(payload)
        if ignore_conflict and table == "payments":
            response = self.client.table(table).upsert(
                payload, on_conflict="attendance_id,installment_number"
            ).execute()
        else:
            response = self.client.table(table).insert(payload).execute()
        data = list(response.data or [])
        if not data:
            raise RuntimeError(f"O Supabase não retornou o registro criado em {table}.")
        self.online = True
        return data[0]

    def update_row(self, table, row_id, payload):
        if not self.authenticated:
            raise RuntimeError("Sem conexão autenticada com o Supabase.")
        payload = self._payload(payload)
        response = self.client.table(table).update(payload).eq("id", row_id).execute()
        data = list(response.data or [])
        if not data:
            raise RuntimeError(f"Registro {row_id} não encontrado ou sem permissão em {table}.")
        self.online = True
        return data[0]

    def delete_row(self, table, row_id):
        if not self.authenticated:
            raise RuntimeError("Sem conexão autenticada com o Supabase.")
        self.client.table(table).delete().eq("id", row_id).execute()
        self.online = True

    def pull_all(self, db):
        if not self.authenticated:
            return
        data = {table: self.fetch_table(table) for table in self.TABLES}
        db.replace_from_cloud(data)
        self.online = True
        self.last_error = ""

    def push_existing_local(self, db):
        if not self.authenticated:
            raise RuntimeError("Faça login no Supabase antes da migração.")
        for table in self.TABLES:
            rows = db.query(f"SELECT * FROM {table} ORDER BY id")
            if not rows:
                continue
            batch = []
            for row in rows:
                batch.append(self._payload(row))
                if len(batch) >= 200:
                    self.client.table(table).upsert(batch).execute()
                    batch = []
            if batch:
                self.client.table(table).upsert(batch).execute()
        try:
            self.client.rpc("fix_identity_sequences").execute()
        except Exception:
            # A função é incluída no supabase_setup.sql. Se não tiver sido criada,
            # os dados ainda são enviados, mas o usuário deve executar o SQL completo.
            pass
        self.online = True


class CloudLoginDialog(QDialog):
    def __init__(self, cloud, config, parent=None):
        super().__init__(parent)
        self.cloud = cloud
        self.config = config
        self.setObjectName("dialog")
        self.setWindowTitle("Acesso online — Funerária Machado")
        self.setFixedWidth(460)

        root = QVBoxLayout(self)
        root.setContentsMargins(28, 26, 28, 26)
        root.setSpacing(14)

        title = QLabel("Acesso ao sistema")
        title.setObjectName("dialogTitle")
        subtitle = QLabel("Entre com uma conta criada no Supabase Auth. Todos os computadores autenticados usarão o mesmo banco de atendimentos.")
        subtitle.setObjectName("muted")
        subtitle.setWordWrap(True)
        root.addWidget(title)
        root.addWidget(subtitle)

        card = QFrame()
        card.setObjectName("card")
        form = QFormLayout(card)
        form.setContentsMargins(18, 18, 18, 18)
        form.setSpacing(13)
        self.email = QLineEdit(config.get("cloud_email", ""))
        self.email.setPlaceholderText("email@empresa.com")
        self.password = QLineEdit()
        self.password.setEchoMode(QLineEdit.Password)
        self.password.setPlaceholderText("Senha")
        self.password.returnPressed.connect(self.try_login)
        form.addRow("E-mail", self.email)
        form.addRow("Senha", self.password)
        root.addWidget(card)

        self.status = QLabel(f"Servidor: {cloud.url}")
        self.status.setObjectName("muted")
        self.status.setWordWrap(True)
        root.addWidget(self.status)

        actions = QHBoxLayout()
        actions.addStretch()
        cancel = QPushButton("Cancelar")
        cancel.clicked.connect(self.reject)
        enter = QPushButton("Entrar")
        enter.setObjectName("primary")
        enter.clicked.connect(self.try_login)
        actions.addWidget(cancel)
        actions.addWidget(enter)
        root.addLayout(actions)

    def try_login(self):
        email = self.email.text().strip()
        password = self.password.text()
        if not email or not password:
            QMessageBox.warning(self, "Login", "Informe e-mail e senha.")
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            self.cloud.sign_in(email, password)
            self.config["cloud_email"] = email
            self.config["supabase_url"] = self.cloud.url
            self.config["supabase_key"] = self.cloud.key
            save_config(self.config)
            self.accept()
        except Exception as exc:
            self.status.setText(f"Falha no login: {exc}")
            QMessageBox.critical(self, "Não foi possível entrar", str(exc))
        finally:
            QApplication.restoreOverrideCursor()


class Database:
    """Banco local SQLite. Não usa servidor, internet ou conexão de rede."""

    def __init__(self, config=None, db_path=DB_FILE):
        self.config = config or {}
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.cloud = None
        self._suspend_cloud = False
        self._register_types()

    def set_cloud(self, cloud):
        self.cloud = cloud

    @staticmethod
    def _register_types():
        sqlite3.register_adapter(Decimal, lambda value: str(value))
        sqlite3.register_adapter(date, lambda value: value.isoformat())
        sqlite3.register_adapter(datetime, lambda value: value.isoformat(sep=" "))
        sqlite3.register_adapter(time, lambda value: value.isoformat())
        sqlite3.register_converter("NUMERIC", lambda raw: Decimal(raw.decode("utf-8")))
        sqlite3.register_converter("DATE", lambda raw: date.fromisoformat(raw.decode("utf-8")))
        sqlite3.register_converter("TIMESTAMP", lambda raw: datetime.fromisoformat(raw.decode("utf-8")))
        sqlite3.register_converter("TIME", lambda raw: time.fromisoformat(raw.decode("utf-8")))

    @contextmanager
    def connect(self):
        conn = sqlite3.connect(
            self.db_path,
            timeout=8,
            detect_types=sqlite3.PARSE_DECLTYPES | sqlite3.PARSE_COLNAMES,
        )
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute("PRAGMA busy_timeout = 8000")
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    @staticmethod
    def _sql(sql):
        # O restante do aplicativo usa placeholders %s; o SQLite usa ?.
        return sql.replace("%s", "?")

    @staticmethod
    def _ensure_column(conn, table, column, definition):
        cols = {row["name"] for row in conn.execute(f"PRAGMA table_info({table})")}
        if column not in cols:
            conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")

    def initialize(self):
        schema = SCHEMA_FILE.read_text(encoding="utf-8")
        with self.connect() as conn:
            conn.executescript(schema)
            # Migrações simples para futuras versões do banco local.
            self._ensure_column(conn, "users", "last_used_at", "TIMESTAMP")
            self._ensure_column(conn, "attendances", "deceased_cpf", "TEXT")
            self._ensure_column(conn, "attendances", "deceased_rg", "TEXT")
            self._ensure_column(conn, "attendances", "family_cpf", "TEXT")
            self._ensure_column(conn, "attendances", "family_rg", "TEXT")
            self._ensure_column(conn, "attendances", "deceased_address", "TEXT")
            self._ensure_column(conn, "attendances", "wake_place", "TEXT")
            self._ensure_column(conn, "attendances", "wake_time", "TEXT")
            self._ensure_column(conn, "attendances", "burial_place", "TEXT")
            self._ensure_column(conn, "attendances", "casket", "TEXT")
            self._ensure_column(conn, "attendances", "ornamentation", "TEXT")
            self._ensure_column(conn, "attendances", "wreath", "TEXT")
            self._ensure_column(conn, "attendances", "staff", "TEXT")
            self._ensure_column(conn, "attendances", "import_source", "TEXT")
            self._ensure_column(conn, "attendances", "created_by", "TEXT")
            self._ensure_column(conn, "attendances", "updated_by", "TEXT")
            self._ensure_column(conn, "attendances", "last_modified_by", "TEXT")
            self._ensure_column(conn, "attendances", "last_modified_at", "TIMESTAMP")
            self._ensure_column(conn, "payments", "registered_by", "TEXT")
            self._ensure_column(conn, "payments", "note", "TEXT")
            conn.execute(
                """
                UPDATE attendances
                SET created_by = COALESCE(
                        created_by,
                        (SELECT l.username FROM audit_log l
                         WHERE l.attendance_id=attendances.id AND l.action='CRIADO'
                         ORDER BY l.created_at ASC, l.id ASC LIMIT 1)
                    ),
                    updated_by = COALESCE(
                        updated_by,
                        (SELECT l.username FROM audit_log l
                         WHERE l.attendance_id=attendances.id AND l.action='EDITADO'
                         ORDER BY l.created_at DESC, l.id DESC LIMIT 1)
                    ),
                    last_modified_by = COALESCE(
                        last_modified_by,
                        (SELECT l.username FROM audit_log l
                         WHERE l.attendance_id=attendances.id
                         ORDER BY l.created_at DESC, l.id DESC LIMIT 1),
                        updated_by, created_by
                    ),
                    last_modified_at = COALESCE(
                        last_modified_at,
                        (SELECT l.created_at FROM audit_log l
                         WHERE l.attendance_id=attendances.id
                         ORDER BY l.created_at DESC, l.id DESC LIMIT 1),
                        updated_at, created_at
                    )
                WHERE created_by IS NULL
                   OR updated_by IS NULL
                   OR last_modified_by IS NULL
                   OR last_modified_at IS NULL
                """
            )

    def query(self, sql, params=()):
        with self.connect() as conn:
            cur = conn.execute(self._sql(sql), tuple(params))
            return [dict(row) for row in cur.fetchall()]

    @staticmethod
    def _sql_literal(token):
        upper = token.strip().upper()
        if upper == "CURRENT_TIMESTAMP":
            return datetime.now()
        if upper == "CURRENT_DATE":
            return date.today()
        if upper == "TRUE":
            return True
        if upper == "FALSE":
            return False
        if upper == "NULL":
            return None
        return token.strip().strip("'\"")

    def _parse_insert_payload(self, sql, params):
        m = re.search(r"INSERT(?:\s+OR\s+IGNORE)?\s+INTO\s+(\w+)\s*\((.*?)\)\s*VALUES\s*\((.*?)\)", sql, re.I | re.S)
        if not m:
            return None
        table = m.group(1)
        columns = [c.strip() for c in m.group(2).split(",")]
        values = [v.strip() for v in m.group(3).split(",")]
        payload, pi = {}, 0
        for col, token in zip(columns, values):
            if "%s" in token:
                payload[col] = params[pi]
                pi += 1
            else:
                payload[col] = self._sql_literal(token)
        return table, payload, bool(re.search(r"INSERT\s+OR\s+IGNORE", sql, re.I))

    def _parse_update_payload(self, sql, params):
        m = re.search(r"UPDATE\s+(\w+)\s+SET\s+(.*?)\s+WHERE\s+id\s*=\s*%s", sql, re.I | re.S)
        if not m:
            return None
        table = m.group(1)
        assignments = [a.strip() for a in m.group(2).split(",")]
        payload, pi = {}, 0
        for assignment in assignments:
            if "=" not in assignment:
                continue
            col, token = assignment.split("=", 1)
            col, token = col.strip(), token.strip()
            if "%s" in token:
                payload[col] = params[pi]
                pi += 1
            else:
                payload[col] = self._sql_literal(token)
        row_id = params[-1]
        return table, row_id, payload

    def _local_upsert_row(self, table, row):
        if not row:
            return
        with self.connect() as conn:
            allowed = {r["name"] for r in conn.execute(f"PRAGMA table_info({table})")}
            cols = [k for k in row.keys() if k in allowed]
            vals = []
            for col in cols:
                value = row[col]
                if isinstance(value, str) and value.endswith("Z") and ("_at" in col or col.endswith("at")):
                    value = value[:-1] + "+00:00"
                vals.append(value)
            placeholders = ",".join("?" for _ in cols)
            update_cols = [c for c in cols if c != "id"]
            if "id" in cols and update_cols:
                updates = ",".join(f"{c}=excluded.{c}" for c in update_cols)
                sql = f"INSERT INTO {table} ({','.join(cols)}) VALUES ({placeholders}) ON CONFLICT(id) DO UPDATE SET {updates}"
            else:
                sql = f"INSERT INTO {table} ({','.join(cols)}) VALUES ({placeholders})"
            conn.execute(sql, vals)

    def replace_from_cloud(self, tables):
        self._suspend_cloud = True
        try:
            with self.connect() as conn:
                for table in ("excel_imports", "audit_log", "payments", "attendances", "users"):
                    conn.execute(f"DELETE FROM {table}")
                for table in ("users", "attendances", "payments", "audit_log", "excel_imports"):
                    for row in tables.get(table, []):
                        allowed = {r["name"] for r in conn.execute(f"PRAGMA table_info({table})")}
                        cols = [k for k in row.keys() if k in allowed]
                        vals = []
                        for col in cols:
                            value = row[col]
                            if isinstance(value, str) and value.endswith("Z") and ("_at" in col or col.endswith("at")):
                                value = value[:-1] + "+00:00"
                            vals.append(value)
                        if not cols:
                            continue
                        placeholders = ",".join("?" for _ in cols)
                        conn.execute(f"INSERT OR REPLACE INTO {table} ({','.join(cols)}) VALUES ({placeholders})", vals)
        finally:
            self._suspend_cloud = False

    def execute(self, sql, params=(), returning=False):
        params = tuple(params)
        cloud_active = bool(self.cloud and self.cloud.authenticated and not self._suspend_cloud)

        if cloud_active:
            insert_info = self._parse_insert_payload(sql, params)
            if insert_info:
                table, payload, ignore_conflict = insert_info
                row = self.cloud.insert_row(table, payload, ignore_conflict=ignore_conflict)
                self._local_upsert_row(table, row)
                return row.get("id") if returning else None

            update_info = self._parse_update_payload(sql, params)
            if update_info:
                table, row_id, payload = update_info
                row = self.cloud.update_row(table, row_id, payload)
                self._local_upsert_row(table, row)
                return None

            delete_match = re.search(r"DELETE\s+FROM\s+(\w+)\s+WHERE\s+id\s*=\s*%s", sql, re.I | re.S)
            if delete_match and params:
                table = delete_match.group(1)
                row_id = params[-1]
                self.cloud.delete_row(table, row_id)
                translated = self._sql(sql)
                with self.connect() as conn:
                    conn.execute(translated, params)
                return None

        translated = self._sql(sql)
        if returning:
            translated = re.sub(r"\s+RETURNING\s+id\s*$", "", translated, flags=re.I | re.S)
        with self.connect() as conn:
            cur = conn.execute(translated, params)
            return cur.lastrowid if returning else None

    def backup_to(self, destination):
        destination = Path(destination)
        destination.parent.mkdir(parents=True, exist_ok=True)
        with self.connect() as source:
            target = sqlite3.connect(destination)
            try:
                source.backup(target)
                target.commit()
            finally:
                target.close()


def normalize_key(value):
    text = str(value or "").strip().lower()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"\s+", " ", text)
    return text


def normalize_person_name(value):
    text = normalize_key(value)
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def excel_date_value(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = str(value).strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            pass
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 8:
        try:
            return date(int(digits[4:8]), int(digits[2:4]), int(digits[0:2]))
        except ValueError:
            return None
    return None


def excel_time_value(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.time().replace(second=0, microsecond=0)
    if isinstance(value, time):
        return value.replace(second=0, microsecond=0)
    if isinstance(value, (int, float)):
        seconds = int(round(float(value) * 24 * 60 * 60)) % (24 * 60 * 60)
        return time(seconds // 3600, (seconds % 3600) // 60)
    raw = str(value).strip()
    match = re.search(r"(\d{1,2})\s*[:hH]\s*(\d{2})", raw)
    if match:
        h, m = int(match.group(1)), int(match.group(2))
        if 0 <= h < 24 and 0 <= m < 60:
            return time(h, m)
    return None


def excel_decimal_value(value):
    if value is None or value == "":
        return Decimal("0")
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    raw = str(value).strip().replace("R$", "").replace(" ", "")
    if "," in raw:
        raw = raw.replace(".", "").replace(",", ".")
    raw = re.sub(r"[^0-9.\-]", "", raw)
    try:
        return Decimal(raw or "0")
    except Exception:
        return Decimal("0")


def calculated_age(birth, reference):
    if not birth:
        return None
    ref = reference or date.today()
    if ref < birth:
        return None
    years = ref.year - birth.year
    if (ref.month, ref.day) < (birth.month, birth.day):
        years -= 1
    return years if 0 <= years <= 130 else None


def unique_destination(folder, filename):
    folder = Path(folder)
    target = folder / filename
    if not target.exists():
        return target
    stem, suffix = Path(filename).stem, Path(filename).suffix
    n = 2
    while True:
        candidate = folder / f"{stem} ({n}){suffix}"
        if not candidate.exists():
            return candidate
        n += 1


class ExcelAttendanceReader:
    """Leitor tolerante para o modelo antigo de atendimento em .xlsx."""

    LABELS = {
        "death_date": ("data do obito", "data do óbito"),
        "death_place": ("local do obito", "local do óbito"),
        "deceased_name": ("nome do falecido",),
        "birth_date": ("data de nascimento",),
        "deceased_address": ("end. falecido", "end falecido", "endereco falecido", "endereço falecido"),
        "family_name": ("nome do responsavel", "nome do responsável"),
        "family_address": ("end. responsavel", "end responsavel", "endereço responsável", "endereco responsavel"),
        "family_phone": ("telefone",),
        "wake_place": ("local do velorio", "local do velório"),
        "burial_place": ("local do sepultamento",),
        "total_value": ("valor total",),
    }

    @staticmethod
    def _clean(value):
        if value is None:
            return ""
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()

    @classmethod
    def read(cls, file_path):
        file_path = Path(file_path)
        book = load_workbook(file_path, data_only=True, read_only=True)
        try:
            sheet = book[book.sheetnames[0]]
            rows = []
            for row in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row or 100, 250), values_only=True):
                vals = list(row[:8])
                rows.append(vals)
        finally:
            book.close()

        def value_right(row, index):
            for j in range(index + 1, len(row)):
                if row[j] not in (None, ""):
                    return row[j]
            return None

        found = {}
        label_positions = {}
        for r_idx, row in enumerate(rows):
            for c_idx, value in enumerate(row):
                key = normalize_key(value)
                if not key:
                    continue
                for field, variants in cls.LABELS.items():
                    if field in found:
                        continue
                    if any(normalize_key(v).rstrip(":") == key.rstrip(":") for v in variants):
                        found[field] = value_right(row, c_idx)
                        label_positions[field] = (r_idx, c_idx)

        # Horário do óbito: procura "Hora" na mesma linha da data do óbito.
        death_time = None
        if "death_date" in label_positions:
            r_idx, _ = label_positions["death_date"]
            row = rows[r_idx]
            for c_idx, value in enumerate(row):
                if normalize_key(value).rstrip(":") == "hora":
                    death_time = excel_time_value(value_right(row, c_idx))
                    break

        # CPF do falecido: primeiro CPF após os dados do falecido; CPF/RG do responsável fica depois do telefone.
        deceased_cpf = ""
        family_cpf = ""
        family_rg = ""
        family_row_start = label_positions.get("family_name", (999, 0))[0]
        for r_idx, row in enumerate(rows):
            for c_idx, value in enumerate(row):
                key = normalize_key(value).rstrip(":")
                if key == "cpf":
                    immediate = row[c_idx + 1] if c_idx + 1 < len(row) else None
                    val = cls._clean(immediate)
                    if r_idx < family_row_start and not deceased_cpf:
                        deceased_cpf = val
                    elif r_idx >= family_row_start and not family_cpf:
                        family_cpf = val
                elif key == "rg" and r_idx >= family_row_start and not family_rg:
                    immediate = row[c_idx + 1] if c_idx + 1 < len(row) else None
                    family_rg = cls._clean(immediate)

        # Hora/faixa do velório na mesma linha de Local do Velório.
        wake_time = ""
        if "wake_place" in label_positions:
            r_idx, _ = label_positions["wake_place"]
            row = rows[r_idx]
            for c_idx, value in enumerate(row):
                if normalize_key(value).rstrip(":") == "hora":
                    wake_time = cls._clean(value_right(row, c_idx))
                    break

        casket = ""
        ornamentation = ""
        wreath = ""
        staff = ""
        extra_lines = []
        payments_marker = None
        recognized_rows = {pos[0] for pos in label_positions.values()}

        for r_idx, row in enumerate(rows):
            nonempty = [cls._clean(v) for v in row if v not in (None, "")]
            if not nonempty:
                continue
            joined = " | ".join(nonempty)
            norm = normalize_key(joined)
            if "pagamentos" in norm and payments_marker is None:
                payments_marker = r_idx
                continue
            for item in nonempty:
                item_norm = normalize_key(item)
                if item_norm.startswith("urna") and not casket:
                    casket = re.sub(r"^\s*urna\s*", "", item, flags=re.I).strip(" :-")
                elif item_norm.startswith("ornamentacao") and not ornamentation:
                    ornamentation = re.sub(r"^\s*ornamenta[cç][aã]o\s*", "", item, flags=re.I).strip(" :-")
                elif item_norm.startswith("coroa") and not wreath:
                    wreath = re.sub(r"^\s*coroa\s*", "", item, flags=re.I).strip(" :-")

        # No modelo antigo os funcionários costumam ficar algumas linhas após urna/ornamentação/coroa.
        for r_idx, row in enumerate(rows):
            if 22 <= r_idx <= 32:
                candidates = [cls._clean(v) for v in row[3:] if v not in (None, "")]
                for candidate in candidates:
                    norm = normalize_key(candidate)
                    if candidate and not any(word in norm for word in ("pendente", "hora", "gav", "pav")):
                        if re.search(r"[A-Za-zÀ-ÿ]{2,}", candidate):
                            staff = candidate if not staff else staff

        # Preserva observações e linhas antigas que não têm campo próprio.
        for r_idx, row in enumerate(rows):
            nonempty = [cls._clean(v) for v in row if v not in (None, "")]
            if not nonempty:
                continue
            if payments_marker is not None and r_idx > payments_marker:
                line = " | ".join(nonempty)
                if line and normalize_key(line) != "pagamentos":
                    extra_lines.append(f"Pagamento/observação do Excel: {line}")
            elif r_idx > 20 and r_idx not in recognized_rows:
                line = " | ".join(nonempty)
                norm = normalize_key(line)
                if norm.startswith("urna"):
                    extras = [item for item in nonempty if not normalize_key(item).startswith("urna")]
                    if extras:
                        extra_lines.append("Informações do serviço: " + " | ".join(extras))
                elif norm.startswith("ornamentacao") or norm.startswith("coroa"):
                    continue
                elif staff and normalize_key(line) == normalize_key(staff):
                    continue
                elif line not in extra_lines and len(line) > 3:
                    extra_lines.append(line)

        death_date = excel_date_value(found.get("death_date"))
        birth_date = excel_date_value(found.get("birth_date"))

        imported_payments = []
        if payments_marker is not None:
            installment = 1
            for r_idx in range(payments_marker + 1, len(rows)):
                row = rows[r_idx]
                values = [v for v in row if v not in (None, "")]
                if not values:
                    continue
                paid_at = None
                amount = Decimal("0")
                receipt = ""
                for value in values:
                    if paid_at is None:
                        paid_at = excel_date_value(value)
                    raw = cls._clean(value)
                    norm = normalize_key(raw)
                    if "recibo" in norm and not receipt:
                        receipt = raw
                    if "r$" in raw.lower() or isinstance(value, (int, float, Decimal)):
                        candidate = excel_decimal_value(value)
                        if candidate > amount:
                            amount = candidate
                if paid_at and amount > 0:
                    imported_payments.append({
                        "installment_number": installment,
                        "amount": amount,
                        "receipt_number": receipt or f"EXCEL-{r_idx + 1}",
                        "paid_at": paid_at,
                        "note": "Importado do Excel: " + " | ".join(cls._clean(v) for v in values),
                    })
                    installment += 1

        result = {
            "deceased_name": cls._clean(found.get("deceased_name")),
            "deceased_cpf": deceased_cpf,
            "deceased_rg": "",
            "birth_date": birth_date,
            "age": calculated_age(birth_date, death_date),
            "death_date": death_date,
            "death_place": cls._clean(found.get("death_place")),
            "death_time": death_time,
            "family_name": cls._clean(found.get("family_name")) or "Não informado",
            "family_cpf": family_cpf,
            "family_rg": family_rg,
            "family_phone": cls._clean(found.get("family_phone")),
            "family_address": cls._clean(found.get("family_address")),
            "deceased_address": cls._clean(found.get("deceased_address")),
            "wake_place": cls._clean(found.get("wake_place")),
            "wake_time": wake_time,
            "burial_place": cls._clean(found.get("burial_place")),
            "casket": casket,
            "ornamentation": ornamentation,
            "wreath": wreath,
            "staff": staff,
            "import_source": file_path.name,
            "total_value": excel_decimal_value(found.get("total_value")),
            "installments": max(1, len(imported_payments)),
            "notes": "\n".join(dict.fromkeys(extra_lines)).strip(),
            "imported_payments": imported_payments,
        }
        missing = []
        if not result["deceased_name"]:
            missing.append("nome do falecido")
        if not result["death_date"]:
            missing.append("data do óbito")
        if missing:
            raise ValueError("Não foi possível localizar: " + ", ".join(missing))
        return result


class ProfileCreateDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("dialog")
        self.setWindowTitle("Criar novo perfil")
        self.setMinimumWidth(470)

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 24, 24, 24)
        root.setSpacing(14)
        title = QLabel("Criar novo perfil")
        title.setObjectName("dialogTitle")
        sub = QLabel("Este nome será gravado em todas as criações, edições e movimentações feitas pelo perfil.")
        sub.setObjectName("muted")
        sub.setWordWrap(True)
        root.addWidget(title)
        root.addWidget(sub)

        card = QFrame()
        card.setObjectName("card")
        form = QFormLayout(card)
        form.setContentsMargins(18, 18, 18, 18)
        form.setSpacing(13)
        self.name = QLineEdit()
        self.name.setMaxLength(120)
        self.name.setPlaceholderText("Ex.: Lucas Abreu")
        self.role = QLineEdit("Atendente")
        self.role.setMaxLength(30)
        self.role.setPlaceholderText("Ex.: Administrador, Financeiro, Atendente")
        form.addRow("Nome do perfil *", self.name)
        form.addRow("Função", self.role)
        root.addWidget(card)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.validate)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def validate(self):
        if not self.name.text().strip():
            QMessageBox.warning(self, "Perfil", "Informe o nome do perfil.")
            return
        self.accept()

    def data(self):
        return self.name.text().strip(), (self.role.text().strip() or "Atendente")


class ProfileSelectionDialog(QDialog):
    def __init__(self, db, current_user="", parent=None):
        super().__init__(parent)
        self.db = db
        self.current_user = current_user
        self.selected_profile = None
        self.setObjectName("profileDialog")
        self.setWindowTitle("Escolher perfil")
        self.resize(660, 560)
        self.setMinimumSize(560, 500)

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 22, 24, 22)
        root.setSpacing(14)

        hero = QFrame()
        hero.setObjectName("profileHero")
        hh = QHBoxLayout(hero)
        hh.setContentsMargins(18, 17, 18, 17)
        hh.setSpacing(14)
        mark = QLabel("M")
        mark.setObjectName("profileHeroMark")
        mark.setAlignment(Qt.AlignCenter)
        mark.setFixedSize(48, 48)
        hh.addWidget(mark, 0, Qt.AlignTop)
        hero_text = QVBoxLayout()
        hero_text.setSpacing(3)
        title = QLabel("Quem está usando o sistema?")
        title.setObjectName("profileHeroTitle")
        sub = QLabel("Selecione seu perfil para continuar. Todas as criações, edições, exclusões e pagamentos ficam vinculados ao perfil ativo.")
        sub.setObjectName("profileHeroSub")
        sub.setWordWrap(True)
        hero_text.addWidget(title)
        hero_text.addWidget(sub)
        hh.addLayout(hero_text, 1)
        root.addWidget(hero)

        header = QHBoxLayout()
        section = QLabel("Perfis disponíveis")
        section.setObjectName("section")
        header.addWidget(section)
        header.addStretch()
        active = QLabel("●  Histórico por usuário ativo")
        active.setObjectName("profileSecurity")
        header.addWidget(active)
        root.addLayout(header)

        card = QFrame()
        card.setObjectName("profileCard")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(10, 10, 10, 10)
        cv.setSpacing(8)
        self.list = QListWidget()
        self.list.setObjectName("profileList")
        self.list.setSpacing(5)
        self.list.itemDoubleClicked.connect(lambda _item: self.accept_selected())
        cv.addWidget(self.list, 1)
        root.addWidget(card, 1)

        footer = QHBoxLayout()
        footer.setSpacing(10)
        create = QPushButton("＋  Criar novo perfil")
        create.setObjectName("secondaryAction")
        create.clicked.connect(self.create_profile)
        choose = QPushButton("Entrar com o perfil selecionado  →")
        choose.setObjectName("primary")
        choose.clicked.connect(self.accept_selected)
        footer.addWidget(create)
        footer.addStretch()
        footer.addWidget(choose)
        root.addLayout(footer)
        self.refresh_profiles()

    def refresh_profiles(self, select_name=None):
        rows = self.db.query(
            "SELECT id, username, display_name, role, active, last_used_at FROM users WHERE active=TRUE ORDER BY display_name"
        )
        self.list.clear()
        target = (select_name or self.current_user or "").strip().lower()
        selected_row = -1
        for idx, row in enumerate(rows):
            role = row.get("role") or "Atendente"
            last = row.get("last_used_at")
            if last:
                try:
                    last_text = last.strftime("%d/%m/%Y às %H:%M")
                except Exception:
                    last_text = str(last)
            else:
                last_text = "Primeiro acesso"
            current = "  •  Perfil atual" if row["display_name"].strip().lower() == (self.current_user or "").strip().lower() else ""
            item = QListWidgetItem(f"{row['display_name']}{current}\n{role}   •   Último acesso: {last_text}")
            item.setIcon(make_profile_icon(row["display_name"]))
            item.setSizeHint(QSize(0, 68))
            item.setData(Qt.UserRole, row)
            self.list.addItem(item)
            if row["display_name"].strip().lower() == target:
                selected_row = idx
        if self.list.count():
            self.list.setCurrentRow(selected_row if selected_row >= 0 else 0)

    def create_profile(self):
        dlg = ProfileCreateDialog(self)
        if not dlg.exec():
            return
        name, role = dlg.data()
        existing = self.db.query(
            "SELECT id,username,display_name,role,active,last_used_at FROM users WHERE LOWER(display_name)=LOWER(%s) LIMIT 1",
            (name,),
        )
        if existing:
            if not existing[0]["active"]:
                self.db.execute("UPDATE users SET active=TRUE, role=%s WHERE id=%s", (role, existing[0]["id"]))
            QMessageBox.information(self, "Perfil", "Já existe um perfil com este nome. Ele foi selecionado.")
            self.refresh_profiles(name)
            return
        username = f"profile_{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
        self.db.execute(
            "INSERT INTO users (username,display_name,role,active,last_used_at) VALUES (%s,%s,%s,TRUE,CURRENT_TIMESTAMP)",
            (username, name, role),
        )
        self.refresh_profiles(name)

    def accept_selected(self):
        item = self.list.currentItem()
        if not item:
            QMessageBox.warning(self, "Perfil", "Escolha um perfil ou crie um novo.")
            return
        self.selected_profile = item.data(Qt.UserRole)
        self.db.execute("UPDATE users SET last_used_at=CURRENT_TIMESTAMP WHERE id=%s", (self.selected_profile["id"],))
        self.accept()


class CompanyCardButton(QToolButton):
    def __init__(self, company, title, subtitle, parent=None):
        super().__init__(parent)
        self.company = company
        self.setObjectName("companyCard")
        self.setToolButtonStyle(Qt.ToolButtonTextUnderIcon)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(190)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.setIcon(make_company_icon(company, 84))
        self.setIconSize(QSize(84, 84))
        self.setText(f"{title}\n{subtitle}")


class CompanySelectionDialog(QDialog):
    """Escolha obrigatória da empresa após selecionar o perfil."""

    def __init__(self, current_user="", parent=None):
        super().__init__(parent)
        self.selected_company = None
        self.setObjectName("companyDialog")
        self.setWindowTitle("Escolher empresa")
        self.setWindowIcon(load_app_icon())
        self.setMinimumSize(650, 390)

        root = QVBoxLayout(self)
        root.setContentsMargins(30, 28, 30, 28)
        root.setSpacing(16)

        title = QLabel(f"Olá, {current_user or 'Usuário'}")
        title.setObjectName("dialogTitle")
        subtitle = QLabel("Qual empresa você deseja acessar agora?")
        subtitle.setObjectName("muted")
        root.addWidget(title)
        root.addWidget(subtitle)

        cards = QHBoxLayout()
        cards.setSpacing(16)

        machado = CompanyCardButton("machado", "FUNERÁRIA MACHADO", "Gestão funerária")
        machado.clicked.connect(lambda: self.choose("machado"))

        caminhos = CompanyCardButton("caminhos", "CAMINHOS DE LUZ", "Funerária + Crematório Pet")
        caminhos.clicked.connect(lambda: self.choose("caminhos"))

        cards.addWidget(machado, 1)
        cards.addWidget(caminhos, 1)
        root.addLayout(cards, 1)

        hint = QLabel(
            "Os bancos locais são separados por empresa. Dentro da Caminhos de Luz, "
            "os registros do Crematório Pet também ficam em uma área própria."
        )
        hint.setObjectName("infoBox")
        hint.setWordWrap(True)
        root.addWidget(hint)

    def choose(self, company):
        self.selected_company = company
        self.accept()


class PDFOptionsDialog(QDialog):
    """Escolhas simples para montar o PDF antes de salvar."""

    def __init__(self, record_type="human", company="machado", parent=None):
        super().__init__(parent)
        self.record_type = record_type
        self.company = company
        self.setObjectName("dialog")
        self.setWindowTitle("Personalizar PDF")
        self.setMinimumWidth(430)

        root = QVBoxLayout(self)
        root.setContentsMargins(22, 20, 22, 20)
        root.setSpacing(13)

        title = QLabel("Gerar PDF personalizado")
        title.setObjectName("dialogTitle")
        root.addWidget(title)
        subtitle = QLabel("Escolha o que deseja incluir. O modelo permanece simples e pronto para impressão.")
        subtitle.setObjectName("muted")
        subtitle.setWordWrap(True)
        root.addWidget(subtitle)

        card = QFrame()
        card.setObjectName("card")
        form = QVBoxLayout(card)
        form.setContentsMargins(16, 14, 16, 14)
        form.setSpacing(9)

        self.title_edit = QLineEdit()
        self.title_edit.setText(
            "Relatório de Atendimento - Crematório Pet"
            if record_type == "pet" else "Relatório de Atendimento"
        )
        self.title_edit.setPlaceholderText("Título do documento")
        form.addWidget(QLabel("Título do PDF"))
        form.addWidget(self.title_edit)

        self.include_documents = QCheckBox("Incluir CPF, RG e endereços")
        self.include_documents.setChecked(False)
        self.include_documents.setVisible(record_type == "human")
        form.addWidget(self.include_documents)

        self.include_details = QCheckBox("Incluir detalhes do atendimento")
        self.include_details.setChecked(True)
        self.include_details.setVisible(record_type == "human")
        form.addWidget(self.include_details)

        self.include_financial = QCheckBox("Incluir resumo financeiro")
        self.include_financial.setChecked(True)
        form.addWidget(self.include_financial)

        self.include_payments = QCheckBox("Incluir histórico de pagamentos")
        self.include_payments.setChecked(False)
        form.addWidget(self.include_payments)

        self.include_notes = QCheckBox("Incluir observações")
        self.include_notes.setChecked(True)
        form.addWidget(self.include_notes)

        self.include_signatures = QCheckBox("Incluir linhas para assinatura")
        self.include_signatures.setChecked(True)
        form.addWidget(self.include_signatures)

        self.open_after = QCheckBox("Abrir o PDF depois de gerar")
        self.open_after.setChecked(True)
        form.addWidget(self.open_after)
        root.addWidget(card)

        actions = QHBoxLayout()
        actions.addStretch()
        cancel = QPushButton("Cancelar")
        cancel.clicked.connect(self.reject)
        generate = QPushButton("Gerar PDF")
        generate.setObjectName("primary" if company == "machado" else "petPrimary")
        generate.clicked.connect(self.accept)
        actions.addWidget(cancel)
        actions.addWidget(generate)
        root.addLayout(actions)

    def options(self):
        return {
            "title": self.title_edit.text().strip() or (
                "Relatório de Atendimento - Crematório Pet" if self.record_type == "pet" else "Relatório de Atendimento"
            ),
            "include_documents": self.include_documents.isChecked() if self.record_type == "human" else False,
            "include_details": self.include_details.isChecked() if self.record_type == "human" else False,
            "include_financial": self.include_financial.isChecked(),
            "include_payments": self.include_payments.isChecked(),
            "include_notes": self.include_notes.isChecked(),
            "include_signatures": self.include_signatures.isChecked(),
            "open_after": self.open_after.isChecked(),
        }


class StepDot(QToolButton):
    """Botão circular usado para navegar livremente entre as etapas."""

    def __init__(self, number, parent=None):
        super().__init__(parent)
        self.setText(str(number))
        self.setFixedSize(38, 38)
        self.setCursor(Qt.PointingHandCursor)
        self.setProperty("active", False)
        self.setObjectName("stepDot")


class AttendanceDialog(QDialog):
    """Cadastro em formato de painel lateral, responsivo e com etapas livres."""

    def __init__(self, record=None, parent=None):
        super().__init__(parent)
        self.record = record or {}
        self.step = 0
        self.setObjectName("attendanceDrawer")
        self.setWindowTitle("Novo Atendimento" if not record else "Editar Atendimento")
        self.setWindowFlags(Qt.Dialog | Qt.FramelessWindowHint)
        self.setModal(True)
        self.setMinimumSize(460, 500)

        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 14)
        root.setSpacing(12)

        header = QHBoxLayout()
        header.setSpacing(10)
        back = QLabel("←")
        back.setObjectName("backGlyph")
        title = QLabel("Novo Atendimento" if not record else "Editar Atendimento")
        title.setObjectName("dialogTitle")
        close_btn = QToolButton()
        close_btn.setText("×")
        close_btn.setObjectName("drawerClose")
        close_btn.setCursor(Qt.PointingHandCursor)
        close_btn.clicked.connect(self.reject)
        header.addWidget(back)
        header.addWidget(title)
        header.addStretch()
        header.addWidget(close_btn)
        root.addLayout(header)

        divider = QFrame()
        divider.setObjectName("drawerDivider")
        divider.setFixedHeight(1)
        root.addWidget(divider)

        steps = QHBoxLayout()
        steps.setContentsMargins(8, 2, 8, 2)
        steps.setSpacing(8)
        self.step_dots = [StepDot(i) for i in (1, 2, 3)]
        self.step_labels = []
        for i, label in enumerate(("Dados", "Pagamentos", "Observações")):
            col = QVBoxLayout()
            col.setSpacing(4)
            col.setAlignment(Qt.AlignCenter)
            dot = self.step_dots[i]
            dot.clicked.connect(lambda checked=False, idx=i: self.go_to_step(idx))
            col.addWidget(dot, 0, Qt.AlignHCenter)

            lbl = QPushButton(label)
            lbl.setObjectName("stepTab")
            lbl.setCursor(Qt.PointingHandCursor)
            lbl.setProperty("active", False)
            lbl.clicked.connect(lambda checked=False, idx=i: self.go_to_step(idx))
            self.step_labels.append(lbl)
            col.addWidget(lbl, 0, Qt.AlignHCenter)
            steps.addLayout(col, 1)

            if i < 2:
                line = QFrame()
                line.setObjectName("stepLine")
                line.setFixedHeight(1)
                steps.addWidget(line, 1)
        root.addLayout(steps)

        navigation_hint = QLabel("Você pode abrir Pagamentos e Observações antes de terminar os dados.")
        navigation_hint.setObjectName("drawerHint")
        navigation_hint.setAlignment(Qt.AlignCenter)
        navigation_hint.setWordWrap(True)
        root.addWidget(navigation_hint)

        self.pages = QStackedWidget()
        root.addWidget(self.pages, 1)
        self.pages.addWidget(self._make_data_step())
        self.pages.addWidget(self._make_payment_step())
        self.pages.addWidget(self._make_notes_step())

        divider2 = QFrame()
        divider2.setObjectName("drawerDivider")
        divider2.setFixedHeight(1)
        root.addWidget(divider2)

        footer = QHBoxLayout()
        footer.setSpacing(10)
        self.cancel_btn = QPushButton("Cancelar")
        self.cancel_btn.clicked.connect(self.reject)
        self.prev_btn = QPushButton("← Voltar")
        self.prev_btn.clicked.connect(self.prev_step)
        self.next_btn = QPushButton("Próximo  →")
        self.next_btn.setObjectName("primary")
        self.next_btn.clicked.connect(self.next_step)
        footer.addWidget(self.cancel_btn)
        footer.addStretch()
        footer.addWidget(self.prev_btn)
        footer.addWidget(self.next_btn)
        root.addLayout(footer)

        self._load_record()
        self._update_step_ui()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self._fit_to_screen)

    def _fit_to_screen(self):
        """Mantém o painel sempre dentro da área útil do monitor."""
        parent = self.parentWidget()
        screen = parent.screen() if parent and parent.screen() else QApplication.primaryScreen()
        if not screen:
            return
        available = screen.availableGeometry()
        margin = 10

        if parent and parent.isVisible():
            pr = parent.frameGeometry()
            width = min(570, max(470, int(pr.width() * 0.40)))
            width = min(width, max(430, available.width() - margin * 2))
            height = min(max(520, pr.height() - margin * 2), available.height() - margin * 2)
            x = pr.right() - width - margin + 1
            y = pr.top() + margin
            x = max(available.left() + margin, min(x, available.right() - width - margin + 1))
            y = max(available.top() + margin, min(y, available.bottom() - height - margin + 1))
        else:
            width = min(570, available.width() - margin * 2)
            height = min(820, available.height() - margin * 2)
            x = available.left() + (available.width() - width) // 2
            y = available.top() + (available.height() - height) // 2

        self.setGeometry(x, y, width, height)

    def _section(self, title, icon="◇"):
        card = QFrame()
        card.setObjectName("formCard")
        v = QVBoxLayout(card)
        v.setContentsMargins(14, 13, 14, 14)
        v.setSpacing(10)
        head = QLabel(f"{icon}  {title}")
        head.setObjectName("section")
        v.addWidget(head)
        return card, v

    def _field(self, label, widget, required=False):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(5)
        lab = QLabel(label + (" *" if required else ""))
        lab.setObjectName("fieldLabelRequired" if required else "fieldLabel")
        v.addWidget(lab)
        v.addWidget(widget)
        return wrap

    def _scroll_container(self):
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        scroll.setObjectName("drawerScroll")
        content = QWidget()
        content.setObjectName("drawerContent")
        layout = QVBoxLayout(content)
        layout.setContentsMargins(0, 2, 4, 10)
        layout.setSpacing(12)
        scroll.setWidget(content)
        return scroll, layout

    def _make_data_step(self):
        scroll, layout = self._scroll_container()

        card, v = self._section("Dados do Falecido", "♙")
        self.name = QLineEdit()
        self.name.setPlaceholderText("Ex.: João da Silva")
        self.deceased_cpf = QLineEdit()
        self.deceased_cpf.setPlaceholderText("Digite o CPF")
        self.deceased_rg = QLineEdit()
        self.deceased_rg.setPlaceholderText("Digite o RG")

        self.birth = typed_date_edit("dd/mm/aaaa")
        self.age = QLineEdit()
        self.age.setReadOnly(True)
        self.age.setPlaceholderText("Calculada automaticamente")
        self.age.setAlignment(Qt.AlignCenter)

        self.death = typed_date_edit("dd/mm/aaaa")
        self.place = QLineEdit()
        self.place.setPlaceholderText("Ex.: Hospital São Lucas")
        self.time = QTimeEdit()
        self.time.setDisplayFormat("HH:mm")

        v.addWidget(self._field("Nome completo", self.name, True))
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self._field("Data de nascimento", self.birth), 2)
        row.addWidget(self._field("Idade", self.age), 1)
        v.addLayout(row)
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self._field("CPF", self.deceased_cpf), 1)
        row.addWidget(self._field("RG", self.deceased_rg), 1)
        v.addLayout(row)
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self._field("Data de falecimento", self.death, True), 2)
        row.addWidget(self._field("Horário do óbito", self.time), 1)
        v.addLayout(row)
        v.addWidget(self._field("Onde faleceu", self.place))
        layout.addWidget(card)

        fcard, fv = self._section("Familiar Responsável", "♧")
        self.family = QLineEdit()
        self.family.setPlaceholderText("Ex.: Maria da Silva")
        self.family_cpf = QLineEdit()
        self.family_cpf.setPlaceholderText("Digite o CPF")
        self.family_rg = QLineEdit()
        self.family_rg.setPlaceholderText("Digite o RG")
        self.phone = QLineEdit()
        self.phone.setPlaceholderText("Digite o telefone")
        self.address = QLineEdit()
        self.address.setPlaceholderText("Digite o endereço completo do familiar responsável")

        fv.addWidget(self._field("Nome completo", self.family, True))
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self._field("CPF", self.family_cpf), 1)
        row.addWidget(self._field("RG", self.family_rg), 1)
        fv.addLayout(row)
        fv.addWidget(self._field("Telefone", self.phone, True))
        fv.addWidget(self._field("Endereço completo", self.address, True))
        layout.addWidget(fcard)
        layout.addStretch()

        self.birth.dateChanged.connect(self._recalculate_age)
        self.death.dateChanged.connect(self._recalculate_age)
        self.birth.textChanged.connect(self._recalculate_age)
        self.death.textChanged.connect(self._recalculate_age)
        return scroll

    def _make_payment_step(self):
        scroll, layout = self._scroll_container()
        card, v = self._section("Condições de Pagamento", "◉")
        intro = QLabel(
            "Defina os dados financeiros agora ou volte a esta etapa depois. "
            "Os valores continuam ocultos no Dashboard."
        )
        intro.setWordWrap(True)
        intro.setObjectName("muted")
        v.addWidget(intro)

        self.total = QDoubleSpinBox()
        self.total.setRange(0, 99999999)
        self.total.setDecimals(2)
        self.total.setPrefix("R$ ")
        self.total.setSingleStep(100)
        self.installments = QSpinBox()
        self.installments.setRange(1, 120)
        self.installments.setValue(1)
        v.addWidget(self._field("Valor total do serviço", self.total))
        v.addWidget(self._field("Número de parcelas", self.installments))

        self.installment_preview = QLabel()
        self.installment_preview.setObjectName("infoBox")
        self.installment_preview.setWordWrap(True)
        v.addWidget(self.installment_preview)
        self.total.valueChanged.connect(self._update_installment_preview)
        self.installments.valueChanged.connect(self._update_installment_preview)
        layout.addWidget(card)

        tip = QLabel("O pagamento efetivo é lançado depois pela aba Financeiro ou pelos detalhes do atendimento.")
        tip.setObjectName("drawerTip")
        tip.setWordWrap(True)
        layout.addWidget(tip)
        layout.addStretch()
        return scroll

    def _make_notes_step(self):
        scroll, layout = self._scroll_container()

        extra, ev = self._section("Informações do Funeral", "◇")
        self.deceased_address = QLineEdit()
        self.deceased_address.setPlaceholderText("Endereço do falecido")
        self.wake_place = QLineEdit()
        self.wake_place.setPlaceholderText("Ex.: Capela A")
        self.wake_time = QLineEdit()
        self.wake_time.setPlaceholderText("Ex.: 10:00 às 15:30")
        self.burial_place = QLineEdit()
        self.burial_place.setPlaceholderText("Local do sepultamento")
        self.casket = QLineEdit()
        self.casket.setPlaceholderText("Urna / modelo")
        self.ornamentation = QLineEdit()
        self.ornamentation.setPlaceholderText("Ornamentação")
        self.wreath = QLineEdit()
        self.wreath.setPlaceholderText("Coroa")
        self.staff = QLineEdit()
        self.staff.setPlaceholderText("Funcionários responsáveis")

        ev.addWidget(self._field("Endereço do falecido", self.deceased_address))
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self._field("Local do velório", self.wake_place), 2)
        row.addWidget(self._field("Horário do velório", self.wake_time), 1)
        ev.addLayout(row)
        ev.addWidget(self._field("Local do sepultamento", self.burial_place))
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self._field("Urna", self.casket), 1)
        row.addWidget(self._field("Ornamentação", self.ornamentation), 1)
        ev.addLayout(row)
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self._field("Coroa", self.wreath), 1)
        row.addWidget(self._field("Funcionários", self.staff), 1)
        ev.addLayout(row)
        layout.addWidget(extra)

        card, v = self._section("Observações", "▤")
        self.notes = QTextEdit()
        self.notes.setPlaceholderText("Registre observações importantes sobre o atendimento...")
        self.notes.setMinimumHeight(180)
        v.addWidget(self.notes)
        layout.addWidget(card)
        layout.addStretch()
        return scroll

    def _load_record(self):
        def qdate(value, fallback):
            if not value:
                return fallback
            if hasattr(value, "year"):
                return QDate(value.year, value.month, value.day)
            return QDate.fromString(str(value), "yyyy-MM-dd")

        self.name.setText(str(self.record.get("deceased_name", "") or ""))
        self.deceased_cpf.setText(str(self.record.get("deceased_cpf", "") or ""))
        self.deceased_rg.setText(str(self.record.get("deceased_rg", "") or ""))
        self.birth.setDate(qdate(self.record.get("birth_date"), self.birth.minimumDate()))
        self.age.setText(str(int(self.record.get("age") or 0)) if self.record.get("age") else "")
        self.death.setDate(qdate(self.record.get("death_date"), self.death.minimumDate()))
        self.place.setText(str(self.record.get("death_place", "") or ""))
        if self.record.get("death_time"):
            self.time.setTime(self.time.time().fromString(str(self.record["death_time"])[:5], "HH:mm"))
        self.family.setText(str(self.record.get("family_name", "") or ""))
        self.family_cpf.setText(str(self.record.get("family_cpf", "") or ""))
        self.family_rg.setText(str(self.record.get("family_rg", "") or ""))
        self.phone.setText(str(self.record.get("family_phone", "") or ""))
        self.address.setText(str(self.record.get("family_address", "") or ""))
        self.deceased_address.setText(str(self.record.get("deceased_address", "") or ""))
        self.wake_place.setText(str(self.record.get("wake_place", "") or ""))
        self.wake_time.setText(str(self.record.get("wake_time", "") or ""))
        self.burial_place.setText(str(self.record.get("burial_place", "") or ""))
        self.casket.setText(str(self.record.get("casket", "") or ""))
        self.ornamentation.setText(str(self.record.get("ornamentation", "") or ""))
        self.wreath.setText(str(self.record.get("wreath", "") or ""))
        self.staff.setText(str(self.record.get("staff", "") or ""))
        self.total.setValue(float(self.record.get("total_value") or 0))
        self.installments.setValue(int(self.record.get("installments") or 1))
        self.notes.setPlainText(str(self.record.get("notes", "") or ""))
        self._update_installment_preview()
        self._recalculate_age()

    def _recalculate_age(self, *_):
        birth = parse_br_date(self.birth.text())
        death = parse_br_date(self.death.text())
        if not birth:
            self.age.clear()
            return
        reference = death if death else QDate.currentDate()
        if reference < birth:
            self.age.clear()
            return
        years = reference.year() - birth.year()
        if (reference.month(), reference.day()) < (birth.month(), birth.day()):
            years -= 1
        if 0 <= years <= 130:
            self.age.setText(str(years))
        else:
            self.age.clear()

    def _update_installment_preview(self):
        total = Decimal(str(self.total.value()))
        installments = max(1, self.installments.value())
        each = total / Decimal(installments)
        self.installment_preview.setText(f"Estimativa: {installments}x de {brl(each)}")

    def _validate_before_save(self):
        missing = []
        if not self.name.text().strip():
            missing.append("Nome do falecido")
        if self.death.date() == self.death.minimumDate():
            missing.append("Data de falecimento")
        if not self.family.text().strip():
            missing.append("Familiar responsável")
        phone_digits = re.sub(r"\D", "", self.phone.text())
        if len(phone_digits) < 10:
            missing.append("Telefone do familiar")
        if not self.address.text().strip():
            missing.append("Endereço do familiar")

        if missing:
            QMessageBox.warning(
                self,
                "Campos obrigatórios",
                "Antes de salvar, complete:\n\n• " + "\n• ".join(missing),
            )
            self.go_to_step(0)
            return False
        return True

    def go_to_step(self, index):
        self.step = max(0, min(2, int(index)))
        self._update_step_ui()

    def next_step(self):
        # A navegação é livre: a validação acontece somente ao salvar.
        if self.step < 2:
            self.step += 1
            self._update_step_ui()
            return
        if self._validate_before_save():
            self.accept()

    def prev_step(self):
        if self.step > 0:
            self.step -= 1
            self._update_step_ui()

    def _update_step_ui(self):
        self.pages.setCurrentIndex(self.step)
        self.prev_btn.setVisible(self.step > 0)
        self.next_btn.setText("Salvar atendimento" if self.step == 2 else "Próximo  →")
        for i, dot in enumerate(self.step_dots):
            dot.setProperty("active", i <= self.step)
            dot.style().unpolish(dot)
            dot.style().polish(dot)
            self.step_labels[i].setProperty("active", i == self.step)
            self.step_labels[i].style().unpolish(self.step_labels[i])
            self.step_labels[i].style().polish(self.step_labels[i])

        current = self.pages.currentWidget()
        if isinstance(current, QScrollArea):
            current.verticalScrollBar().setValue(0)

    def data(self):
        birth_date = None if self.birth.date() == self.birth.minimumDate() else self.birth.date().toPython()
        death_date = None if self.death.date() == self.death.minimumDate() else self.death.date().toPython()
        return {
            "deceased_name": self.name.text().strip(),
            "deceased_cpf": self.deceased_cpf.text().strip(),
            "deceased_rg": self.deceased_rg.text().strip(),
            "birth_date": birth_date,
            "age": int(self.age.text()) if self.age.text().isdigit() else None,
            "death_date": death_date,
            "death_place": self.place.text().strip(),
            "death_time": self.time.time().toString("HH:mm"),
            "family_name": self.family.text().strip(),
            "family_cpf": self.family_cpf.text().strip(),
            "family_rg": self.family_rg.text().strip(),
            "family_phone": self.phone.text().strip(),
            "family_address": self.address.text().strip(),
            "deceased_address": self.deceased_address.text().strip(),
            "wake_place": self.wake_place.text().strip(),
            "wake_time": self.wake_time.text().strip(),
            "burial_place": self.burial_place.text().strip(),
            "casket": self.casket.text().strip(),
            "ornamentation": self.ornamentation.text().strip(),
            "wreath": self.wreath.text().strip(),
            "staff": self.staff.text().strip(),
            "import_source": self.record.get("import_source") or "",
            "total_value": Decimal(str(self.total.value())),
            "installments": self.installments.value(),
            "notes": self.notes.toPlainText().strip(),
        }


class PaymentDialog(QDialog):
    def __init__(self, installment, suggested, parent=None, pet=False):
        super().__init__(parent)
        self.setObjectName("dialog")
        dialog_title = "Registrar pagamento PET" if pet else "Registrar pagamento"
        self.setWindowTitle(dialog_title)
        self.setMinimumWidth(480)
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 24, 24, 24)
        title = QLabel(dialog_title)
        title.setObjectName("dialogTitle")
        root.addWidget(title)

        card = QFrame()
        card.setObjectName("card")
        form = QFormLayout(card)
        form.setContentsMargins(18, 18, 18, 18)
        form.setSpacing(13)
        self.installment = QSpinBox()
        self.installment.setRange(1, 120)
        self.installment.setValue(installment)
        self.amount = QDoubleSpinBox()
        self.amount.setRange(0.01, 99999999)
        self.amount.setDecimals(2)
        self.amount.setPrefix("R$ ")
        self.amount.setValue(float(suggested))
        self.receipt = QLineEdit()
        self.receipt.setPlaceholderText("Número do recibo")
        self.paid_at = typed_date_edit("dd/mm/aaaa")
        self.paid_at.setDate(QDate.currentDate())
        self.note = QTextEdit()
        self.note.setPlaceholderText(
            "Ex.: Pagamento PET recebido via PIX, comprovante entregue ao responsável..."
            if pet else
            "Ex.: Pagamento recebido via PIX, comprovante entregue ao familiar..."
        )
        self.note.setFixedHeight(86)
        form.addRow("Parcela", self.installment)
        form.addRow("Valor pago", self.amount)
        form.addRow("Nº do recibo", self.receipt)
        form.addRow("Data do pagamento", self.paid_at)
        form.addRow("Anotação", self.note)
        root.addWidget(card)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.validate)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def validate(self):
        if not self.receipt.text().strip():
            QMessageBox.warning(self, "Recibo", "Informe o número do recibo.")
            return
        self.accept()

    def data(self):
        return (
            self.installment.value(),
            Decimal(str(self.amount.value())),
            self.receipt.text().strip(),
            self.paid_at.date().toPython(),
            self.note.toPlainText().strip(),
        )


class PetAttendanceDialog(QDialog):
    """Cadastro PET totalmente separado do atendimento funerário humano."""

    def __init__(self, record=None, parent=None):
        super().__init__(parent)
        self.record = record or {}
        self.setObjectName("attendanceDrawer")
        self.setWindowTitle("Atendimento PET")
        self.setMinimumSize(650, 650)
        self.resize(720, 720)

        root = QVBoxLayout(self)
        root.setContentsMargins(26, 24, 26, 24)
        root.setSpacing(14)

        head = QHBoxLayout()
        titles = QVBoxLayout()
        title = QLabel("Crematório Pet")
        title.setObjectName("dialogTitle")
        subtitle = QLabel(
            "Cadastro exclusivo para atendimentos PET. Estes dados não são misturados "
            "com os atendimentos funerários."
        )
        subtitle.setObjectName("muted")
        subtitle.setWordWrap(True)
        titles.addWidget(title)
        titles.addWidget(subtitle)
        head.addLayout(titles, 1)
        close_btn = QToolButton()
        close_btn.setText("×")
        close_btn.setObjectName("drawerClose")
        close_btn.clicked.connect(self.reject)
        head.addWidget(close_btn, 0, Qt.AlignTop)
        root.addLayout(head)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        content = QWidget()
        body = QVBoxLayout(content)
        body.setContentsMargins(0, 0, 8, 0)
        body.setSpacing(14)

        pet_card = QFrame()
        pet_card.setObjectName("formCard")
        pet_form = QFormLayout(pet_card)
        pet_form.setContentsMargins(18, 18, 18, 18)
        pet_form.setSpacing(12)

        self.pet_name = QLineEdit()
        self.pet_name.setPlaceholderText("Nome do pet")
        self.species = QLineEdit()
        self.species.setPlaceholderText("Ex.: Cão, gato...")
        self.breed = QLineEdit()
        self.breed.setPlaceholderText("Raça (opcional)")
        self.service_date = typed_date_edit("dd/mm/aaaa")
        self.service_date.setDate(QDate.currentDate())

        pet_form.addRow("Nome do pet *", self.pet_name)
        pet_form.addRow("Espécie", self.species)
        pet_form.addRow("Raça", self.breed)
        pet_form.addRow("Data do atendimento *", self.service_date)
        body.addWidget(pet_card)

        responsible_card = QFrame()
        responsible_card.setObjectName("formCard")
        responsible_form = QFormLayout(responsible_card)
        responsible_form.setContentsMargins(18, 18, 18, 18)
        responsible_form.setSpacing(12)

        self.responsible_name = QLineEdit()
        self.responsible_name.setPlaceholderText("Nome do responsável")
        self.responsible_phone = QLineEdit()
        self.responsible_phone.setPlaceholderText("(00) 00000-0000")
        responsible_form.addRow("Responsável *", self.responsible_name)
        responsible_form.addRow("Telefone", self.responsible_phone)
        body.addWidget(responsible_card)

        finance_card = QFrame()
        finance_card.setObjectName("formCard")
        finance_form = QFormLayout(finance_card)
        finance_form.setContentsMargins(18, 18, 18, 18)
        finance_form.setSpacing(12)

        self.total_value = QDoubleSpinBox()
        self.total_value.setRange(0, 99999999)
        self.total_value.setDecimals(2)
        self.total_value.setPrefix("R$ ")
        self.installments = QSpinBox()
        self.installments.setRange(1, 120)
        self.notes = QTextEdit()
        self.notes.setPlaceholderText("Observações do atendimento PET...")
        self.notes.setMinimumHeight(110)

        finance_form.addRow("Valor total", self.total_value)
        finance_form.addRow("Parcelas", self.installments)
        finance_form.addRow("Observações", self.notes)
        body.addWidget(finance_card)
        body.addStretch()
        scroll.setWidget(content)
        root.addWidget(scroll, 1)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.validate)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

        if self.record:
            self.load_record()

    def load_record(self):
        self.pet_name.setText(str(self.record.get("pet_name") or ""))
        self.species.setText(str(self.record.get("species") or ""))
        self.breed.setText(str(self.record.get("breed") or ""))
        service_date = self.record.get("service_date")
        if service_date:
            try:
                if isinstance(service_date, date):
                    qd = QDate(service_date.year, service_date.month, service_date.day)
                else:
                    qd = QDate.fromString(str(service_date)[:10], "yyyy-MM-dd")
                if qd.isValid():
                    self.service_date.setDate(qd)
            except Exception:
                pass
        self.responsible_name.setText(str(self.record.get("responsible_name") or ""))
        self.responsible_phone.setText(str(self.record.get("responsible_phone") or ""))
        self.total_value.setValue(float(self.record.get("total_value") or 0))
        self.installments.setValue(int(self.record.get("installments") or 1))
        self.notes.setPlainText(str(self.record.get("notes") or ""))

    def validate(self):
        if not self.pet_name.text().strip():
            QMessageBox.warning(self, "Atendimento PET", "Informe o nome do pet.")
            return
        if not self.responsible_name.text().strip():
            QMessageBox.warning(self, "Atendimento PET", "Informe o nome do responsável.")
            return
        if not self.service_date.date().isValid():
            QMessageBox.warning(self, "Atendimento PET", "Informe uma data válida.")
            return
        self.accept()

    def data(self):
        return {
            "pet_name": self.pet_name.text().strip(),
            "species": self.species.text().strip(),
            "breed": self.breed.text().strip(),
            "service_date": self.service_date.date().toPython(),
            "responsible_name": self.responsible_name.text().strip(),
            "responsible_phone": self.responsible_phone.text().strip(),
            "total_value": Decimal(str(self.total_value.value())),
            "installments": self.installments.value(),
            "notes": self.notes.toPlainText().strip(),
        }


class DashboardCard(QFrame):
    def __init__(self, icon, label, value="0", hint="", parent=None):
        super().__init__(parent)
        self.setObjectName("metricCard")
        self.setMinimumHeight(102)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(13)

        badge = QLabel(icon)
        badge.setObjectName("metricIcon")
        badge.setFixedSize(40, 40)
        badge.setAlignment(Qt.AlignCenter)
        layout.addWidget(badge, 0, Qt.AlignTop)

        text = QVBoxLayout()
        text.setSpacing(2)
        self.label = QLabel(label)
        self.label.setObjectName("metricLabel")
        self.value = QLabel(str(value))
        self.value.setObjectName("metricValue")
        self.hint = QLabel(hint)
        self.hint.setObjectName("metricHint")
        text.addWidget(self.label)
        text.addWidget(self.value)
        text.addWidget(self.hint)
        text.addStretch()
        layout.addLayout(text, 1)

    def set_data(self, value, hint=""):
        self.value.setText(str(value))
        self.hint.setText(hint)


class RecordDetailDialog(QDialog):
    def __init__(self, attendance, payments, audit_rows, parent=None, pdf_callback=None):
        super().__init__(parent)
        self.setObjectName("dialog")
        self.setWindowTitle(attendance["deceased_name"])
        screen = QApplication.primaryScreen()
        if screen:
            area = screen.availableGeometry()
            self.resize(min(700, max(600, int(area.width() * 0.50))), min(700, max(560, int(area.height() * 0.90))))
        else:
            self.resize(660, 660)
        self.setMinimumSize(580, 540)

        self.attendance = attendance
        self.payments = payments
        self.audit_rows = audit_rows
        self.pdf_callback = pdf_callback

        a = attendance
        pays = payments
        paid = sum((Decimal(p["amount"]) for p in pays), Decimal("0"))
        total = Decimal(a["total_value"] or 0)
        remaining = max(Decimal("0"), total - paid)
        installment_value = total / Decimal(max(1, int(a["installments"] or 1)))
        status = "Pago" if total > 0 and paid >= total else "Pendente"

        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        root.setSpacing(12)

        hero = QFrame()
        hero.setObjectName("detailHero")
        hv = QVBoxLayout(hero)
        hv.setContentsMargins(16, 16, 16, 14)
        hv.setSpacing(10)

        top = QHBoxLayout()
        top.setSpacing(10)
        avatar = QLabel((a["deceased_name"] or "?")[:1].upper())
        avatar.setObjectName("detailHeroAvatar")
        avatar.setAlignment(Qt.AlignCenter)
        avatar.setFixedSize(40, 40)
        top.addWidget(avatar, 0, Qt.AlignTop)

        meta = QVBoxLayout()
        meta.setSpacing(1)
        title = QLabel(a["deceased_name"] or "Sem nome")
        title.setObjectName("detailHeroTitle")
        subtitle = QLabel(f"Familiar responsável: {a.get('family_name') or '-'}")
        subtitle.setObjectName("detailHeroSub")
        meta.addWidget(title)
        meta.addWidget(subtitle)
        top.addLayout(meta, 1)

        chip = QLabel(status)
        chip.setObjectName("detailStatusChipPaid" if status == "Pago" else "detailStatusChip")
        chip.setAlignment(Qt.AlignCenter)
        chip.setMinimumWidth(82)
        top.addWidget(chip, 0, Qt.AlignTop)
        hv.addLayout(top)

        stats = QHBoxLayout()
        stats.setSpacing(8)
        stats.addWidget(self._mini_stat("Valor total", brl(total)), 1)
        stats.addWidget(self._mini_stat("Pago", brl(paid)), 1)
        stats.addWidget(self._mini_stat("Em aberto", brl(remaining)), 1)
        hv.addLayout(stats)
        root.addWidget(hero)

        tab_bar = QFrame()
        tab_bar.setObjectName("detailTabsBar")
        tab_layout = QHBoxLayout(tab_bar)
        tab_layout.setContentsMargins(6, 6, 6, 6)
        tab_layout.setSpacing(6)
        self.detail_tabs = []
        for idx, name in enumerate(("Dados", "Responsável", "Pagamentos", "Observações", "Histórico")):
            btn = QPushButton(name)
            btn.setObjectName("detailTab")
            btn.setCheckable(True)
            btn.clicked.connect(lambda checked=False, i=idx: self._set_detail_page(i))
            tab_layout.addWidget(btn, 1)
            self.detail_tabs.append(btn)
        root.addWidget(tab_bar)

        self.detail_stack = QStackedWidget()
        self.detail_stack.addWidget(self._build_data_page(a))
        self.detail_stack.addWidget(self._build_responsible_page(a))
        self.detail_stack.addWidget(self._build_payments_page(a, pays, total, paid, remaining, installment_value))
        self.detail_stack.addWidget(self._build_notes_page(a))
        self.detail_stack.addWidget(self._build_history_page(audit_rows))
        root.addWidget(self.detail_stack, 1)

        actions = QHBoxLayout()
        if self.pdf_callback:
            pdf_btn = QPushButton("Gerar PDF")
            pdf_btn.setObjectName("primary")
            pdf_btn.clicked.connect(self.pdf_callback)
            actions.addWidget(pdf_btn)
        actions.addStretch()
        close_btn = QPushButton("Fechar")
        close_btn.clicked.connect(self.accept)
        actions.addWidget(close_btn)
        root.addLayout(actions)

        self._set_detail_page(0)

    def _mini_stat(self, label, value):
        card = QFrame()
        card.setObjectName("detailMiniStat")
        v = QVBoxLayout(card)
        v.setContentsMargins(12, 10, 12, 10)
        v.setSpacing(3)
        l1 = QLabel(label)
        l1.setObjectName("detailMiniLabel")
        l2 = QLabel(value)
        l2.setObjectName("detailMiniValue")
        v.addWidget(l1)
        v.addWidget(l2)
        return card

    def _make_scroll_page(self, child):
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(child)
        return scroll

    def _row(self, icon, label, value):
        row = QFrame()
        row.setObjectName("detailInfoRow")
        h = QHBoxLayout(row)
        h.setContentsMargins(12, 10, 12, 10)
        h.setSpacing(10)
        ico = QLabel(icon)
        ico.setObjectName("detailInfoIcon")
        ico.setAlignment(Qt.AlignCenter)
        ico.setFixedSize(28, 28)
        h.addWidget(ico, 0, Qt.AlignTop)

        mid = QVBoxLayout()
        mid.setSpacing(2)
        t = QLabel(label)
        t.setObjectName("detailInfoLabel")
        v = QLabel(str(value or "-"))
        v.setObjectName("detailInfoValue")
        v.setWordWrap(True)
        mid.addWidget(t)
        mid.addWidget(v)
        h.addLayout(mid, 1)
        return row

    def _detail_field_card(self, title, fields, subtitle=None):
        card = QFrame()
        card.setObjectName("card")
        v = QVBoxLayout(card)
        v.setContentsMargins(16, 16, 16, 16)
        v.setSpacing(10)
        head = QLabel(title)
        head.setObjectName("section")
        v.addWidget(head)
        if subtitle:
            sub = QLabel(subtitle)
            sub.setObjectName("muted")
            sub.setWordWrap(True)
            v.addWidget(sub)
        grid = QGridLayout()
        grid.setContentsMargins(0, 2, 0, 0)
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(12)
        for idx, (label, value) in enumerate(fields):
            cell = QFrame()
            cell.setObjectName("detailFieldCell")
            cv = QVBoxLayout(cell)
            cv.setContentsMargins(14, 12, 14, 12)
            cv.setSpacing(4)
            lab = QLabel(label)
            lab.setObjectName("detailGridLabel")
            val = QLabel(str(value or "-"))
            val.setObjectName("detailGridValue")
            val.setWordWrap(True)
            cv.addWidget(lab)
            cv.addWidget(val)
            grid.addWidget(cell, idx // 2, idx % 2)
        v.addLayout(grid)
        return card

    def _build_data_page(self, a):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(4, 4, 4, 4)
        v.setSpacing(12)

        identity_fields = [
            ("Nome completo", a.get("deceased_name") or "-"),
            ("Data de nascimento", a["birth_date"].strftime("%d/%m/%Y") if a.get("birth_date") else "-"),
            ("Idade", a.get("age") or "-"),
            ("CPF", a.get("deceased_cpf") or "-"),
            ("RG", a.get("deceased_rg") or "-"),
            ("Endereço do falecido", a.get("deceased_address") or "-"),
        ]
        event_fields = [
            ("Data de falecimento", a["death_date"].strftime("%d/%m/%Y") if a.get("death_date") else "-"),
            ("Horário do óbito", str(a.get("death_time"))[:5] if a.get("death_time") else "-"),
            ("Local do falecimento", a.get("death_place") or "-"),
        ]
        control_fields = [
            ("Criado por", a.get("created_by") or "-"),
            ("Última edição por", a.get("updated_by") or "-"),
            ("Última movimentação por", a.get("last_modified_by") or a.get("created_by") or "-"),
            ("Última movimentação", a.get("last_modified_at").strftime("%d/%m/%Y %H:%M") if a.get("last_modified_at") else "-"),
        ]
        v.addWidget(self._detail_field_card("Informações do falecido", identity_fields))
        v.addWidget(self._detail_field_card("Dados do óbito", event_fields))
        v.addWidget(self._detail_field_card("Controle do registro", control_fields))
        v.addStretch()
        return self._make_scroll_page(wrap)

    def _build_responsible_page(self, a):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(4, 4, 4, 4)
        v.setSpacing(12)
        fields = [
            ("Nome completo", a.get("family_name") or "-"),
            ("CPF", a.get("family_cpf") or "-"),
            ("RG", a.get("family_rg") or "-"),
            ("Telefone", a.get("family_phone") or "-"),
            ("Endereço completo", a.get("family_address") or "-"),
        ]
        v.addWidget(self._detail_field_card(
            "Familiar responsável",
            fields,
            "Dados de contato e identificação da pessoa responsável pelo atendimento."
        ))
        v.addStretch()
        return self._make_scroll_page(wrap)

    def _build_payments_page(self, a, pays, total, paid, remaining, installment_value):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(2, 2, 2, 2)
        v.setSpacing(10)

        summary_card = QFrame()
        summary_card.setObjectName("card")
        sv = QVBoxLayout(summary_card)
        sv.setContentsMargins(12, 12, 12, 12)
        sv.setSpacing(8)
        st = QLabel("Resumo financeiro")
        st.setObjectName("section")
        sv.addWidget(st)
        sv.addWidget(self._row("💰", "Valor total do serviço", brl(total)))
        sv.addWidget(self._row("📦", "Parcelamento", f"{a['installments']}x de aproximadamente {brl(installment_value)}"))
        sv.addWidget(self._row("✅", "Total pago", brl(paid)))
        sv.addWidget(self._row("⚠", "Valor em aberto", brl(remaining)))
        v.addWidget(summary_card)

        table_card = QFrame()
        table_card.setObjectName("card")
        tv = QVBoxLayout(table_card)
        tv.setContentsMargins(12, 12, 12, 12)
        tv.setSpacing(8)
        tt = QLabel("Pagamentos registrados")
        tt.setObjectName("section")
        tv.addWidget(tt)
        table = QTableWidget(0, 5)
        setup_table(table, ["Parcela", "Valor", "Recibo", "Data", "Registrado por"])
        table.setRowCount(len(pays))
        for r, p in enumerate(pays):
            vals = [
                p["installment_number"], brl(p["amount"]), p["receipt_number"],
                p["paid_at"].strftime("%d/%m/%Y"), p.get("registered_by") or "-"
            ]
            for c, item in enumerate(vals):
                table.setItem(r, c, QTableWidgetItem(str(item)))
        table.setMinimumHeight(220)
        tv.addWidget(table)
        if pays:
            note_title = QLabel("Últimas anotações")
            note_title.setObjectName("section")
            tv.addWidget(note_title)
            for p in pays[:5]:
                if p.get("note"):
                    tv.addWidget(self._row("📝", p["paid_at"].strftime("%d/%m/%Y"), p.get("note") or "-"))
        else:
            empty = QLabel("Nenhum pagamento registrado ainda.")
            empty.setObjectName("muted")
            tv.addWidget(empty)
        v.addWidget(table_card)
        v.addStretch()
        return self._make_scroll_page(wrap)

    def _build_notes_page(self, a):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(2, 2, 2, 2)
        v.setSpacing(10)

        funeral_fields = [
            ("Local do velório", a.get("wake_place") or "-"),
            ("Horário do velório", a.get("wake_time") or "-"),
            ("Local do sepultamento", a.get("burial_place") or "-"),
            ("Urna", a.get("casket") or "-"),
            ("Ornamentação", a.get("ornamentation") or "-"),
            ("Coroa", a.get("wreath") or "-"),
            ("Funcionários", a.get("staff") or "-"),
            ("Origem do cadastro", a.get("import_source") or "Cadastro manual"),
        ]
        v.addWidget(self._detail_field_card("Informações do funeral", funeral_fields))

        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(12, 12, 12, 12)
        cv.setSpacing(8)
        title = QLabel("Observações do atendimento")
        title.setObjectName("section")
        cv.addWidget(title)
        text = QLabel(a.get("notes") or "Nenhuma observação registrada.")
        text.setWordWrap(True)
        text.setObjectName("infoBox")
        cv.addWidget(text)
        v.addWidget(card)
        v.addStretch()
        return self._make_scroll_page(wrap)

    def _build_history_page(self, audit_rows):
        wrap = QWidget()
        v = QVBoxLayout(wrap)
        v.setContentsMargins(2, 2, 2, 2)
        v.setSpacing(10)
        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(12, 12, 12, 12)
        cv.setSpacing(8)
        title = QLabel("Histórico de alterações")
        title.setObjectName("section")
        cv.addWidget(title)
        if audit_rows:
            for row in audit_rows:
                when = row["created_at"].strftime("%d/%m/%Y %H:%M") if row.get("created_at") else "-"
                line = QFrame()
                line.setObjectName("detailInfoRow")
                lv = QVBoxLayout(line)
                lv.setContentsMargins(12, 10, 12, 10)
                lv.setSpacing(4)
                top = QLabel(f"{row.get('action') or '-'}  •  {row.get('username') or '-'}")
                top.setObjectName("detailInfoValue")
                info = QLabel(when)
                info.setObjectName("detailInfoLabel")
                details = QLabel(row.get("details") or "-")
                details.setWordWrap(True)
                lv.addWidget(top)
                lv.addWidget(info)
                lv.addWidget(details)
                cv.addWidget(line)
        else:
            empty = QLabel("Nenhuma movimentação registrada.")
            empty.setObjectName("muted")
            cv.addWidget(empty)
        v.addWidget(card)
        v.addStretch()
        return self._make_scroll_page(wrap)

    def _set_detail_page(self, index):
        self.detail_stack.setCurrentIndex(index)
        for i, btn in enumerate(self.detail_tabs):
            btn.setChecked(i == index)
            btn.setProperty("active", i == index)
            btn.style().unpolish(btn)
            btn.style().polish(btn)



def setup_table(table, headers):
    table.setColumnCount(len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    table.verticalHeader().setVisible(False)
    table.verticalHeader().setDefaultSectionSize(56)
    table.setSelectionBehavior(QAbstractItemView.SelectRows)
    table.setSelectionMode(QAbstractItemView.SingleSelection)
    table.setEditTriggers(QAbstractItemView.NoEditTriggers)
    table.setShowGrid(False)
    table.setAlternatingRowColors(False)
    table.setFocusPolicy(Qt.NoFocus)


class ExcelImportDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.main = parent
        self.rows = []
        self.setObjectName("dialog")
        self.setWindowTitle("Importar atendimentos do Excel")
        self.resize(900, 620)
        self.setMinimumSize(720, 520)

        root = QVBoxLayout(self)
        root.setContentsMargins(22, 20, 22, 20)
        root.setSpacing(14)

        header = QHBoxLayout()
        title_box = QVBoxLayout()
        title = QLabel("Importar atendimentos do Excel")
        title.setObjectName("dialogTitle")
        sub = QLabel("Coloque os arquivos .xlsx em Aguardando. O aplicativo confere os dados e evita cadastros duplicados.")
        sub.setObjectName("muted")
        sub.setWordWrap(True)
        title_box.addWidget(title)
        title_box.addWidget(sub)
        header.addLayout(title_box, 1)
        open_btn = QPushButton("Abrir pasta Aguardando")
        open_btn.clicked.connect(self.open_folder)
        header.addWidget(open_btn)
        root.addLayout(header)

        path_box = QLabel(str(IMPORT_PENDING_DIR))
        path_box.setObjectName("infoBox")
        path_box.setTextInteractionFlags(Qt.TextSelectableByMouse)
        root.addWidget(path_box)

        metrics = QHBoxLayout()
        self.found_card = DashboardCard("▤", "Arquivos encontrados", "0", "Na pasta Aguardando")
        self.ready_card = DashboardCard("✓", "Prontos", "0", "Podem ser cadastrados")
        self.duplicate_card = DashboardCard("◇", "Já cadastrados", "0", "Serão ignorados")
        self.error_card = DashboardCard("!", "Com erro", "0", "Irão para Com Erro")
        for card in (self.found_card, self.ready_card, self.duplicate_card, self.error_card):
            metrics.addWidget(card, 1)
        root.addLayout(metrics)

        table_card = QFrame()
        table_card.setObjectName("card")
        tv = QVBoxLayout(table_card)
        tv.setContentsMargins(14, 14, 14, 14)
        tv.setSpacing(10)
        top = QHBoxLayout()
        label = QLabel("Arquivos aguardando importação")
        label.setObjectName("section")
        top.addWidget(label)
        top.addStretch()
        refresh_btn = QPushButton("Atualizar lista")
        refresh_btn.clicked.connect(self.refresh_files)
        top.addWidget(refresh_btn)
        tv.addLayout(top)

        self.table = QTableWidget()
        setup_table(self.table, ["Arquivo", "Falecido", "Data do óbito", "Status"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        tv.addWidget(self.table, 1)
        root.addWidget(table_card, 1)

        footer = QHBoxLayout()
        info = QLabel("Após o processamento, os arquivos são movidos para Importados ou Com Erro.")
        info.setObjectName("muted")
        info.setWordWrap(True)
        footer.addWidget(info, 1)
        close = QPushButton("Fechar")
        close.clicked.connect(self.reject)
        self.import_btn = QPushButton("Importar arquivos")
        self.import_btn.setObjectName("primary")
        self.import_btn.clicked.connect(self.import_all)
        footer.addWidget(close)
        footer.addWidget(self.import_btn)
        root.addLayout(footer)
        self.refresh_files()

    def open_folder(self):
        IMPORT_PENDING_DIR.mkdir(parents=True, exist_ok=True)
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(IMPORT_PENDING_DIR)))

    def refresh_files(self):
        self.rows = []
        files = sorted(
            [p for p in IMPORT_PENDING_DIR.iterdir() if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm")],
            key=lambda p: p.name.lower(),
        )
        for path in files:
            try:
                record = ExcelAttendanceReader.read(path)
                duplicate = self.main.find_duplicate_attendance(record)
                if duplicate:
                    status = "Já cadastrado"
                else:
                    status = "Pronto"
                self.rows.append({"path": path, "record": record, "status": status, "error": "", "duplicate": duplicate})
            except Exception as exc:
                self.rows.append({"path": path, "record": None, "status": "Erro", "error": str(exc), "duplicate": None})

        self.table.setRowCount(len(self.rows))
        ready = duplicates = errors = 0
        for r, item in enumerate(self.rows):
            record = item.get("record") or {}
            status = item["status"]
            if status == "Pronto":
                ready += 1
            elif status == "Já cadastrado":
                duplicates += 1
            else:
                errors += 1
            values = [
                item["path"].name,
                record.get("deceased_name") or item.get("error") or "-",
                record.get("death_date").strftime("%d/%m/%Y") if record.get("death_date") else "-",
                status,
            ]
            for c, value in enumerate(values):
                cell = QTableWidgetItem(str(value))
                if c == 3:
                    if status == "Pronto":
                        cell.setForeground(QColor("#57d69a"))
                    elif status == "Já cadastrado":
                        cell.setForeground(QColor("#f1c56b"))
                    else:
                        cell.setForeground(QColor("#ff7180"))
                    if item.get("error"):
                        cell.setToolTip(item["error"])
                self.table.setItem(r, c, cell)

        self.found_card.set_data(len(self.rows), "Na pasta Aguardando")
        self.ready_card.set_data(ready, "Podem ser cadastrados")
        self.duplicate_card.set_data(duplicates, "Serão ignorados")
        self.error_card.set_data(errors, "Irão para Com Erro")
        self.import_btn.setEnabled(bool(self.rows))

    def import_all(self):
        if not self.rows:
            QMessageBox.information(self, "Importação", "Não há arquivos para processar.")
            return
        ready = sum(1 for item in self.rows if item["status"] == "Pronto")
        duplicates = sum(1 for item in self.rows if item["status"] == "Já cadastrado")
        errors = sum(1 for item in self.rows if item["status"] == "Erro")
        question = (
            f"Processar {len(self.rows)} arquivo(s)?\n\n"
            f"• {ready} pronto(s) para cadastrar\n"
            f"• {duplicates} já cadastrado(s)\n"
            f"• {errors} com erro"
        )
        if QMessageBox.question(self, "Confirmar importação", question) != QMessageBox.Yes:
            return

        imported = skipped = failed = 0
        for item in list(self.rows):
            try:
                if item["status"] == "Erro":
                    self.main.finish_excel_import_error(item["path"], item.get("error") or "Erro ao ler planilha")
                    failed += 1
                elif item["status"] == "Já cadastrado":
                    self.main.finish_excel_duplicate(item["path"], item["record"], item.get("duplicate"))
                    skipped += 1
                else:
                    self.main.import_excel_attendance(item["path"], item["record"])
                    imported += 1
            except Exception as exc:
                try:
                    self.main.finish_excel_import_error(item["path"], str(exc))
                except Exception:
                    pass
                failed += 1

        self.main.refresh_all()
        self.refresh_files()
        QMessageBox.information(
            self,
            "Importação concluída",
            f"Importados: {imported}\nJá cadastrados: {skipped}\nCom erro: {failed}",
        )


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.cfg = load_config()
        self.cloud = CloudSync(self.cfg)  # reservado para a integração com o novo Supabase
        self.cloud_online = False
        self.current_id = None
        self.connected = False
        self.startup_cancelled = False
        self.company = None
        self.nav_buttons = {}
        self.folder_filter = (None, None)
        self.finance_values_visible = True
        self.setWindowIcon(load_app_icon())

        # 1) Perfis são compartilhados entre as duas empresas.
        self.profile_db = Database(self.cfg, PROFILE_DB_FILE)
        try:
            self.profile_db.initialize()
            self.connected = True
        except Exception as exc:
            QMessageBox.critical(self, "Perfis", f"Não foi possível abrir o banco de perfis.\n\n{exc}")
            self.startup_cancelled = True
            return

        self.db = self.profile_db
        self.seed_legacy_profile()
        if not self.choose_profile(startup=True):
            self.startup_cancelled = True
            return

        # 2) Somente depois de escolher o perfil o usuário escolhe a empresa.
        company_dialog = CompanySelectionDialog(self.cfg.get("current_user", ""), self)
        if not company_dialog.exec() or not company_dialog.selected_company:
            self.startup_cancelled = True
            return
        if not self.apply_company_context(company_dialog.selected_company):
            self.startup_cancelled = True
            return

        self.setWindowTitle(f"{self.company_name} — Gestão")
        self.setWindowIcon(make_company_icon(self.company))
        screen = QApplication.primaryScreen()
        if screen:
            available = screen.availableGeometry()
            self.resize(
                min(1480, max(960, int(available.width() * 0.94))),
                min(900, max(600, int(available.height() * 0.92))),
            )
        else:
            self.resize(1280, 760)
        self.setMinimumSize(900, 560)

        self.build_ui()
        self.refresh_all(sync_cloud=False)
        self.timer = QTimer(self)
        self.timer.timeout.connect(lambda: self.refresh_all(sync_cloud=False))
        self.timer.start(int(self.cfg.get("refresh_seconds", 10)) * 1000)

    def apply_company_context(self, company):
        self.company = company
        self.cfg["current_company"] = self.company
        save_config(self.cfg)

        if self.company == "caminhos":
            self.db_file = CAMINHOS_DB_FILE
            self.backup_dir = CAMINHOS_BACKUP_DIR
            self.company_name = "Caminhos de Luz"
            self.page_names = [
                "Dashboard", "Atendimentos", "Crematório Pet", "Calendário", "Financeiro",
                "Relatórios", "Configurações", "Usuários", "Backups"
            ]
        else:
            self.db_file = MACHADO_DB_FILE
            self.backup_dir = MACHADO_BACKUP_DIR
            self.company_name = "Funerária Machado"
            self.page_names = [
                "Dashboard", "Atendimentos", "Calendário", "Financeiro",
                "Relatórios", "Configurações", "Usuários", "Backups"
            ]

        self.page_indices = {name: i for i, name in enumerate(self.page_names)}
        self.db = Database(self.cfg, self.db_file)
        self.db.set_cloud(self.cloud)
        self.ensure_connection()
        if not self.connected:
            return False

        apply_style(QApplication.instance(), self.company)
        self.setWindowTitle(f"{self.company_name} — Gestão")
        self.setWindowIcon(make_company_icon(self.company))
        return True

    def show_start_screen(self):
        dialog = CompanySelectionDialog(self.cfg.get("current_user", ""), self)
        if not dialog.exec() or not dialog.selected_company:
            return
        selected = dialog.selected_company
        if selected == self.company:
            return
        self.switch_company(selected)

    def switch_company(self, company):
        if hasattr(self, "timer") and self.timer.isActive():
            self.timer.stop()
        self.current_id = None
        self.folder_filter = (None, None)
        self.nav_buttons = {}
        old = self.takeCentralWidget()
        if old is not None:
            old.deleteLater()
        if not self.apply_company_context(company):
            QMessageBox.critical(self, "Empresa", "Não foi possível abrir a empresa selecionada.")
            return
        self.build_ui()
        self.refresh_all(sync_cloud=False)
        if hasattr(self, "timer"):
            self.timer.start(int(self.cfg.get("refresh_seconds", 10)) * 1000)

    # ---------- UI ----------
    def build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        layout = QHBoxLayout(root)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        layout.addWidget(self._make_sidebar())

        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(0, 0, 0, 0)
        rv.setSpacing(0)
        rv.addWidget(self._make_topbar())

        self.stack = QStackedWidget()
        self.stack.addWidget(self.make_home())
        self.stack.addWidget(self.make_attendances())
        if self.company == "caminhos":
            self.stack.addWidget(self.make_pet_page())
        self.stack.addWidget(self.make_calendar())
        self.stack.addWidget(self.make_finance())
        self.stack.addWidget(self.make_reports())
        self.stack.addWidget(self.make_config_page())
        self.stack.addWidget(self.make_users_page())
        self.stack.addWidget(self.make_backups_page())
        rv.addWidget(self.stack, 1)
        layout.addWidget(right, 1)
        self.navigate("Dashboard")

    def _make_sidebar(self):
        sidebar = QFrame()
        sidebar.setObjectName("sidebar")
        sidebar.setFixedWidth(230)
        sv = QVBoxLayout(sidebar)
        sv.setContentsMargins(8, 12, 8, 10)
        sv.setSpacing(8)

        brand = QWidget()
        brand_row = QHBoxLayout(brand)
        brand_row.setContentsMargins(8, 4, 6, 10)
        brand_row.setSpacing(10)
        brand_icon = QLabel()
        brand_icon.setObjectName("brandIcon")
        brand_icon.setPixmap(make_company_icon(self.company, 46).pixmap(46, 46))
        brand_icon.setFixedSize(46, 46)
        brand_row.addWidget(brand_icon, 0, Qt.AlignTop)
        brand_text = QVBoxLayout()
        brand_text.setContentsMargins(0, 0, 0, 0)
        brand_text.setSpacing(0)
        if self.company == "caminhos":
            title_text = "CAMINHOS\nDE LUZ"
            subtitle_text = "GESTÃO DE ATENDIMENTOS"
        else:
            title_text = "FUNERÁRIA\nMACHADO"
            subtitle_text = "RESPEITO E DIGNIDADE"
        brand_title = QLabel(title_text)
        brand_title.setObjectName("logo")
        brand_title.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        brand_sub = QLabel(subtitle_text)
        brand_sub.setObjectName("logoSub")
        brand_sub.setAlignment(Qt.AlignLeft)
        brand_text.addWidget(brand_title)
        brand_text.addWidget(brand_sub)
        brand_row.addLayout(brand_text, 1)
        sv.addWidget(brand)

        nav_scroll = QScrollArea()
        nav_scroll.setObjectName("sidebarScroll")
        nav_scroll.setWidgetResizable(True)
        nav_scroll.setFrameShape(QFrame.NoFrame)
        nav_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        nav_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        nav_content = QWidget()
        nv = QVBoxLayout(nav_content)
        nv.setContentsMargins(0, 0, 0, 0)
        nv.setSpacing(3)

        nav = [
            ("⌂", "Dashboard"),
            ("▤", "Atendimentos"),
        ]
        if self.company == "caminhos":
            nav.append(("♧", "Crematório Pet"))
        nav.extend([
            ("◫", "Calendário"),
            ("◉", "Financeiro"),
            ("≣", "Relatórios"),
            ("⚙", "Configurações"),
            ("◌", "Usuários"),
            ("◇", "Backups"),
        ])
        for glyph, name in nav:
            btn = QPushButton(name)
            btn.setIcon(make_glyph_icon(glyph) if self.company == "machado" else make_glyph_icon(
                glyph, fg="#6f5847", bg="#f3ebe4", border="#d8c3b2"
            ))
            btn.setIconSize(QSize(20, 20))
            btn.setObjectName("sideNav")
            btn.setProperty("active", False)
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda checked=False, n=name: self.navigate(n))
            nv.addWidget(btn)
            self.nav_buttons[name] = btn

        nv.addStretch()
        self.sidebar_folders = None
        nav_scroll.setWidget(nav_content)
        sv.addWidget(nav_scroll, 1)

        new_btn = QPushButton("＋  Novo Atendimento")
        new_btn.setObjectName("primary")
        new_btn.setMinimumHeight(40)
        new_btn.clicked.connect(self.create_attendance)
        sv.addWidget(new_btn)

        if self.company == "caminhos":
            pet_btn = QPushButton("♧  Novo Atendimento PET")
            pet_btn.setObjectName("petPrimary")
            pet_btn.setMinimumHeight(40)
            pet_btn.clicked.connect(self.create_pet_attendance)
            sv.addWidget(pet_btn)
        return sidebar

    def _make_topbar(self):
        bar = QFrame()
        bar.setObjectName("topbar")
        bar.setFixedHeight(58)
        h = QHBoxLayout(bar)
        h.setContentsMargins(22, 8, 22, 8)
        h.setSpacing(12)
        menu = QLabel("☰")
        menu.setObjectName("menuGlyph")
        h.addWidget(menu)
        start_btn = QPushButton("Tela inicial")
        start_btn.setObjectName("topBackButton")
        start_btn.setIcon(make_company_icon(self.company, 18))
        start_btn.setCursor(Qt.PointingHandCursor)
        start_btn.setToolTip("Voltar para a tela inicial e trocar entre Machado e Caminhos de Luz.")
        start_btn.clicked.connect(self.show_start_screen)
        h.addWidget(start_btn)
        h.addStretch(1)
        self.global_search = QLineEdit()
        self.global_search.setObjectName("topSearch")
        self.global_search.setPlaceholderText("⌕   Pesquise nos atendimentos humanos por nome, familiar ou data...")
        self.global_search.setMaximumWidth(430)
        self.global_search.returnPressed.connect(self.global_search_submit)
        h.addWidget(self.global_search, 2)
        h.addStretch(1)
        bell = QToolButton()
        bell.setText("♧")
        bell.setObjectName("topIcon")
        bell.setToolTip("Aplicativo em modo local; novo Supabase será configurado na etapa final.")
        h.addWidget(bell)
        self.cloud_status = QLabel("● Local")
        self.cloud_status.setObjectName("cloudStatus")
        h.addWidget(self.cloud_status)
        avatar = QLabel("◯")
        avatar.setObjectName("avatar")
        h.addWidget(avatar)
        user_box = QVBoxLayout()
        user_box.setSpacing(0)
        self.top_user = QLabel(self.cfg.get("current_user", "Administrador"))
        self.top_user.setObjectName("topUser")
        self.top_role = QLabel(self.cfg.get("current_role", "Administrador"))
        self.top_role.setObjectName("topRole")
        user_box.addWidget(self.top_user)
        user_box.addWidget(self.top_role)
        h.addLayout(user_box)
        return bar

    def page_shell(self, title, subtitle=""):
        page = QWidget()
        v = QVBoxLayout(page)
        v.setContentsMargins(24, 22, 24, 24)
        v.setSpacing(14)
        title_row = QHBoxLayout()
        title_box = QVBoxLayout()
        title_box.setSpacing(2)
        lab = QLabel(title)
        lab.setObjectName("pageTitle")
        page._title_label = lab
        title_box.addWidget(lab)
        if subtitle:
            sub = QLabel(subtitle)
            sub.setObjectName("muted")
            title_box.addWidget(sub)
        title_row.addLayout(title_box)
        title_row.addStretch()
        v.addLayout(title_row)
        return page, v, title_row

    def make_home(self):
        user = self.cfg.get("current_user", "Lucas")
        subtitle = (
            "Resumo exclusivo dos atendimentos humanos. O Crematório Pet possui uma aba separada."
            if self.company == "caminhos"
            else "Veja o resumo dos atendimentos e acesse rapidamente o que precisa."
        )
        page, v, title_row = self.page_shell(f"Olá, {user}!  👋", subtitle)
        self.home_greeting = page._title_label
        new_btn = QPushButton("＋ Novo Atendimento")
        new_btn.setObjectName("primary")
        new_btn.clicked.connect(self.create_attendance)
        title_row.addWidget(new_btn)
        if self.company == "caminhos":
            pet_btn = QPushButton("♧ Novo PET")
            pet_btn.setObjectName("petPrimary")
            pet_btn.clicked.connect(self.create_pet_attendance)
            title_row.addWidget(pet_btn)

        metrics = QHBoxLayout()
        metrics.setSpacing(10)
        year = datetime.now().year
        label_base = "Atendimentos humanos" if self.company == "caminhos" else "Atendimentos"
        self.card_year = DashboardCard("▤", f"{label_base} ({year})", "0", "Total no ano")
        self.card_month = DashboardCard("▣", f"{label_base} (Mês)", "0", "Neste mês")
        self.card_recent = DashboardCard("◫", "Últimos 30 dias", "0", "Novos atendimentos humanos" if self.company == "caminhos" else "Novos atendimentos")
        self.card_notes = DashboardCard("◇", "Com observação", "0", "Registros humanos com anotação" if self.company == "caminhos" else "Registros com anotação")
        for card in (self.card_year, self.card_month, self.card_recent, self.card_notes):
            metrics.addWidget(card, 1)
        v.addLayout(metrics)

        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(16, 15, 16, 16)
        cv.setSpacing(12)
        head = QHBoxLayout()
        sect = QLabel("Últimos 10 atendimentos humanos" if self.company == "caminhos" else "Últimos 10 atendimentos")
        sect.setObjectName("section")
        head.addWidget(sect)
        head.addStretch()
        self.home_search = QLineEdit()
        self.home_search.setPlaceholderText("⌕  Buscar por falecido, familiar ou data...")
        self.home_search.setMaximumWidth(260)
        self.home_search.textChanged.connect(self.refresh_dashboard)
        self.home_date = typed_date_edit("Filtrar por data")
        self.home_date.dateChanged.connect(self.refresh_dashboard)
        head.addWidget(self.home_search)
        head.addWidget(self.home_date)
        cv.addLayout(head)

        self.recent = QTableWidget()
        setup_table(self.recent, ["Nome", "Data de Falecimento", "Familiar Responsável", "Status", "Ações"])
        self.recent.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.recent.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.recent.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.recent.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.recent.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.recent.doubleClicked.connect(self.open_recent_selection)
        cv.addWidget(self.recent, 1)

        all_btn = QPushButton("Ver atendimentos humanos  →" if self.company == "caminhos" else "Ver todos os atendimentos  →")
        all_btn.clicked.connect(lambda: self.navigate("Atendimentos"))
        cv.addWidget(all_btn, 0, Qt.AlignHCenter)
        v.addWidget(card, 1)
        return page

    def make_attendances(self):
        page, v, title_row = self.page_shell("Atendimentos", "Consulte, filtre e gerencie todos os registros.")
        import_btn = QPushButton("↓ Importar Excel")
        import_btn.setToolTip("Ler atendimentos antigos da pasta Importar Excel/Aguardando")
        import_btn.clicked.connect(self.open_excel_import)
        title_row.addWidget(import_btn)
        new_btn = QPushButton("＋ Novo Atendimento")
        new_btn.setObjectName("primary")
        new_btn.clicked.connect(self.create_attendance)
        title_row.addWidget(new_btn)

        filters = QFrame()
        filters.setObjectName("card")
        fh = QHBoxLayout(filters)
        fh.setContentsMargins(14, 12, 14, 12)
        self.att_search = QLineEdit()
        self.att_search.setPlaceholderText("⌕  Buscar por falecido, familiar ou data (dd/mm/aaaa)...")
        self.att_search.textChanged.connect(self.refresh_attendance_table)
        self.att_date = typed_date_edit("Qualquer data")
        self.att_date.dateChanged.connect(self.refresh_attendance_table)
        clear = QPushButton("Limpar filtros")
        clear.clicked.connect(self.clear_attendance_filters)
        fh.addWidget(self.att_search, 2)
        fh.addWidget(self.att_date, 1)
        fh.addWidget(clear)
        v.addWidget(filters)

        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(16, 15, 16, 16)
        self.att_title = QLabel("Todos os atendimentos")
        self.att_title.setObjectName("section")
        cv.addWidget(self.att_title)
        self.att_table = QTableWidget()
        setup_table(self.att_table, ["Nome", "Falecimento", "Familiar", "Valor total", "Status", "Ações"])
        self.att_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.att_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.att_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.att_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.att_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.att_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeToContents)
        self.att_table.doubleClicked.connect(self.open_att_selection)
        cv.addWidget(self.att_table, 1)
        v.addWidget(card, 1)
        return page

    def make_pet_page(self):
        page, v, title_row = self.page_shell(
            "Crematório Pet",
            "Atendimentos PET separados dos registros funerários humanos."
        )
        new_btn = QPushButton("♧ Novo Atendimento PET")
        new_btn.setObjectName("petPrimary")
        new_btn.clicked.connect(self.create_pet_attendance)
        title_row.addWidget(new_btn)

        filters = QFrame()
        filters.setObjectName("card")
        fh = QHBoxLayout(filters)
        fh.setContentsMargins(14, 12, 14, 12)
        self.pet_search = QLineEdit()
        self.pet_search.setPlaceholderText("⌕  Buscar por pet, responsável, espécie ou data...")
        self.pet_search.textChanged.connect(self.refresh_pet_table)
        clear = QPushButton("Limpar busca")
        clear.clicked.connect(self.pet_search.clear)
        fh.addWidget(self.pet_search, 1)
        fh.addWidget(clear)
        v.addWidget(filters)

        info = QLabel(
            "Área exclusiva do Crematório Pet. Pagamentos e observações PET ficam armazenados "
            "separadamente e não aparecem no Financeiro dos atendimentos humanos."
        )
        info.setObjectName("infoBox")
        info.setWordWrap(True)
        v.addWidget(info)

        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(16, 15, 16, 16)
        title = QLabel("Atendimentos PET")
        title.setObjectName("section")
        cv.addWidget(title)

        self.pet_table = QTableWidget()
        setup_table(
            self.pet_table,
            ["Pet", "Responsável", "Data", "Valor total", "Pago", "Saldo", "Ações"]
        )
        self.pet_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.pet_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.pet_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.pet_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.pet_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.pet_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeToContents)
        self.pet_table.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeToContents)
        self.pet_table.doubleClicked.connect(self.open_pet_selection)
        cv.addWidget(self.pet_table, 1)
        v.addWidget(card, 1)
        return page

    def make_calendar(self):
        page, v, _ = self.page_shell("Calendário", "Selecione uma data para ver os atendimentos registrados.")
        body = QHBoxLayout()
        body.setSpacing(14)
        cal_card = QFrame()
        cal_card.setObjectName("card")
        cv = QVBoxLayout(cal_card)
        cv.setContentsMargins(14, 14, 14, 14)
        self.calendar = QCalendarWidget()
        self.calendar.setGridVisible(False)
        self.calendar.selectionChanged.connect(self.refresh_calendar)
        self.calendar.currentPageChanged.connect(lambda *_: self.refresh_calendar())
        cv.addWidget(self.calendar)
        body.addWidget(cal_card, 1)

        list_card = QFrame()
        list_card.setObjectName("card")
        lv = QVBoxLayout(list_card)
        lv.setContentsMargins(16, 15, 16, 16)
        self.calendar_title = QLabel("Atendimentos do dia")
        self.calendar_title.setObjectName("section")
        lv.addWidget(self.calendar_title)
        self.calendar_hint = QLabel("Selecione uma data para listar os atendimentos registrados.")
        self.calendar_hint.setObjectName("muted")
        lv.addWidget(self.calendar_hint)
        self.calendar_table = QTableWidget()
        setup_table(self.calendar_table, ["Nome", "Familiar", "Horário do óbito", "Ações"])
        self.calendar_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.calendar_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.calendar_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.calendar_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        lv.addWidget(self.calendar_table)
        body.addWidget(list_card, 2)
        v.addLayout(body, 1)
        return page

    def make_finance(self):
        page, v, title_row = self.page_shell("Financeiro", "Acompanhe pagamentos e valores fora da tela inicial.")

        self.finance_eye_btn = QToolButton()
        self.finance_eye_btn.setObjectName("valueToggle")
        self.finance_eye_btn.setIcon(make_action_icon("◉", size=22))
        self.finance_eye_btn.setIconSize(QSize(22, 22))
        self.finance_eye_btn.setToolTip("Ocultar valores")
        self.finance_eye_btn.setCursor(Qt.PointingHandCursor)
        self.finance_eye_btn.clicked.connect(self.toggle_finance_values)
        title_row.addWidget(self.finance_eye_btn)

        metrics = QHBoxLayout()
        metrics.setSpacing(10)
        self.fin_received_month = DashboardCard("◉", "Recebido no mês", brl(0), "Pagamentos registrados")
        self.fin_open = DashboardCard("◇", "Em aberto", brl(0), "Saldo total a receber")
        self.fin_paid_count = DashboardCard("✓", "Pagamentos (30 dias)", "0", "Últimos 30 dias")
        for card in (self.fin_received_month, self.fin_open, self.fin_paid_count):
            card.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
            metrics.addWidget(card, 1)
        v.addLayout(metrics)

        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(16, 15, 16, 16)
        head = QHBoxLayout()
        title = QLabel("Últimas anotações de pagamento — últimos 30 dias")
        title.setObjectName("section")
        head.addWidget(title)
        head.addStretch()
        privacy = QLabel("Os valores podem ser ocultados pelo botão de visualização no topo.")
        privacy.setObjectName("muted")
        head.addWidget(privacy)
        cv.addLayout(head)
        self.finance_table = QTableWidget()
        setup_table(self.finance_table, ["Registrado em", "Data pgto", "Falecido", "Parcela", "Valor", "Recibo", "Anotação", "Registrado por"])
        self.finance_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.finance_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.finance_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.finance_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.finance_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.finance_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeToContents)
        self.finance_table.horizontalHeader().setSectionResizeMode(6, QHeaderView.Stretch)
        self.finance_table.horizontalHeader().setSectionResizeMode(7, QHeaderView.Stretch)
        cv.addWidget(self.finance_table)
        v.addWidget(card, 1)
        return page

    def make_reports(self):
        page, v, _ = self.page_shell("Relatórios", "Acompanhe as últimas alterações realizadas pelos perfis do sistema.")

        metrics = QHBoxLayout()
        metrics.setSpacing(10)
        self.report_last_create = DashboardCard("＋", "Último cadastro", "-", "Nenhum registro")
        self.report_last_edit = DashboardCard("✎", "Última edição", "-", "Nenhum registro")
        self.report_last_delete = DashboardCard("×", "Última exclusão", "-", "Nenhum registro")
        for card in (self.report_last_create, self.report_last_edit, self.report_last_delete):
            card.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
            metrics.addWidget(card, 1)
        v.addLayout(metrics)

        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(16, 15, 16, 16)
        cv.setSpacing(10)
        head = QHBoxLayout()
        title = QLabel("Últimas atualizações do sistema")
        title.setObjectName("section")
        head.addWidget(title)
        head.addStretch()
        hint = QLabel("Perfil • ação • atendimento • data/hora")
        hint.setObjectName("muted")
        head.addWidget(hint)
        cv.addLayout(head)
        self.audit_table = QTableWidget()
        setup_table(self.audit_table, ["Data / Hora", "Perfil", "Ação", "Atendimento", "Detalhes"])
        self.audit_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.audit_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.audit_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.audit_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.audit_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        cv.addWidget(self.audit_table)
        v.addWidget(card, 1)
        return page

    def make_config_page(self):
        page, v, _ = self.page_shell(
            "Configurações",
            "Informações desta instalação. O novo Supabase será configurado na etapa final."
        )
        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(18, 17, 18, 18)
        title = QLabel("Armazenamento atual")
        title.setObjectName("section")
        cv.addWidget(title)
        self.config_summary = QLabel()
        self.config_summary.setObjectName("infoBox")
        self.config_summary.setWordWrap(True)
        cv.addWidget(self.config_summary)
        row = QHBoxLayout()
        open_data = QPushButton("Abrir pasta de dados")
        open_data.setObjectName("primary")
        open_data.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(USER_DIR))))
        test = QPushButton("Verificar banco local")
        test.clicked.connect(self.test_connection)
        row.addWidget(open_data)
        row.addWidget(test)
        row.addStretch()
        cv.addLayout(row)
        v.addWidget(card)

        future = QFrame()
        future.setObjectName("card")
        fv = QVBoxLayout(future)
        fv.setContentsMargins(18, 17, 18, 18)
        ft = QLabel("Supabase — próxima etapa")
        ft.setObjectName("section")
        fv.addWidget(ft)
        note = QLabel(
            "A integração online foi propositalmente deixada desativada nesta versão. "
            "Quando o novo projeto Supabase for criado, conectaremos os bancos e as tabelas "
            "das duas empresas sem reutilizar as credenciais do projeto anterior."
        )
        note.setObjectName("muted")
        note.setWordWrap(True)
        fv.addWidget(note)
        v.addWidget(future)
        v.addStretch()
        return page

    def make_users_page(self):
        page, v, _ = self.page_shell("Usuários", "Escolha quem está usando o sistema ou crie um novo perfil.")
        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(18, 17, 18, 18)
        title = QLabel("Perfil ativo")
        title.setObjectName("section")
        cv.addWidget(title)
        self.user_summary = QLabel()
        self.user_summary.setObjectName("infoBox")
        self.user_summary.setWordWrap(True)
        cv.addWidget(self.user_summary)
        actions = QHBoxLayout()
        change = QPushButton("Escolher outro perfil")
        change.setObjectName("primary")
        change.clicked.connect(lambda: self.choose_profile(startup=False))
        create = QPushButton("＋ Criar novo perfil")
        create.clicked.connect(self.create_new_profile)
        actions.addWidget(change)
        actions.addWidget(create)
        actions.addStretch()
        cv.addLayout(actions)
        v.addWidget(card)

        list_card = QFrame()
        list_card.setObjectName("card")
        lv = QVBoxLayout(list_card)
        lv.setContentsMargins(18, 17, 18, 18)
        lt = QLabel("Perfis disponíveis")
        lt.setObjectName("section")
        lv.addWidget(lt)
        self.users_table = QTableWidget()
        setup_table(self.users_table, ["Perfil", "Função", "Último acesso", "Status"])
        self.users_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.users_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.users_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.users_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.users_table.doubleClicked.connect(lambda _index: self.activate_user_from_table())
        lv.addWidget(self.users_table)
        v.addWidget(list_card, 1)
        return page

    def make_backups_page(self):
        page, v, _ = self.page_shell("Backups", "Proteja os registros armazenados neste computador.")
        card = QFrame()
        card.setObjectName("card")
        cv = QVBoxLayout(card)
        cv.setContentsMargins(18, 17, 18, 18)
        title = QLabel("Dados e segurança")
        title.setObjectName("section")
        cv.addWidget(title)
        text = QLabel(
            f"Esta versão está em modo local. O banco de {self.company_name} é separado dos dados da outra empresa.\n\n"
            "Crie backups regularmente. A sincronização com o novo Supabase será adicionada somente na etapa final."
        )
        text.setWordWrap(True)
        text.setObjectName("muted")
        cv.addWidget(text)
        path = QLabel(f"Banco local: {self.db_file}\nBackups: {self.backup_dir}")
        path.setObjectName("infoBox")
        path.setTextInteractionFlags(Qt.TextSelectableByMouse)
        cv.addWidget(path)
        row = QHBoxLayout()
        backup_btn = QPushButton("Criar backup agora")
        backup_btn.setObjectName("primary")
        backup_btn.clicked.connect(self.create_backup)
        open_btn = QPushButton("Abrir pasta de backups")
        open_btn.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.backup_dir))))
        row.addWidget(backup_btn)
        row.addWidget(open_btn)
        row.addStretch()
        cv.addLayout(row)
        v.addWidget(card)
        v.addStretch()
        return page

    # ---------- Navigation ----------
    def navigate(self, name):
        idx = self.page_indices[name]
        self.stack.setCurrentIndex(idx)
        for nav_name, btn in self.nav_buttons.items():
            btn.setProperty("active", nav_name == name)
            btn.style().unpolish(btn)
            btn.style().polish(btn)
        if name == "Dashboard":
            self.refresh_dashboard()
        elif name == "Atendimentos":
            self.refresh_attendance_table()
        elif name == "Crematório Pet":
            self.refresh_pet_table()
        elif name == "Calendário":
            self.refresh_calendar()
        elif name == "Financeiro":
            self.refresh_finance()
        elif name == "Relatórios":
            self.refresh_reports()
        elif name == "Configurações":
            self.refresh_static_pages()
        elif name == "Usuários":
            self.refresh_static_pages()
            self.refresh_users()
            QTimer.singleShot(0, lambda: self.choose_profile(startup=False))

    def global_search_submit(self):
        text = self.global_search.text().strip()
        self.navigate("Atendimentos")
        self.att_search.setText(text)

    def sidebar_folder_clicked(self, item):
        data = item.data(Qt.UserRole)
        if not data:
            return
        self.folder_filter = data
        self.att_date.setDate(self.att_date.minimumDate())
        self.att_search.clear()
        self.navigate("Atendimentos")
        y, m = data
        self.att_title.setText(f"{MONTHS[m - 1]} de {y}" if m else f"Atendimentos de {y}")
        self.refresh_attendance_table()

    # ---------- Banco local ----------
    def ensure_connection(self):
        try:
            self.db.initialize()
            self.connected = True
        except Exception as exc:
            self.connected = False
            QMessageBox.critical(
                self,
                "Banco local",
                f"Não foi possível abrir o banco de dados local.\n\n{exc}\n\nPasta de dados: {USER_DIR}",
            )

    def ensure_cloud_login(self):
        dlg = CloudLoginDialog(self.cloud, self.cfg, self)
        if dlg.exec():
            self.cloud_online = True
            self.update_cloud_status()
            return True
        return False

    def initial_cloud_sync(self):
        try:
            local_count = self.db.query("SELECT COUNT(*) qty FROM attendances")[0]["qty"]
            remote_has_data = self.cloud.has_remote_data()
            if remote_has_data:
                self.cloud.pull_all(self.db)
            elif local_count:
                answer = QMessageBox.question(
                    self,
                    "Migrar dados para o Supabase",
                    f"O banco online está vazio e este computador possui {local_count} atendimento(s) local(is).\n\n"
                    "Enviar agora todos os atendimentos, pagamentos, perfis e histórico para o Supabase?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.Yes,
                )
                if answer == QMessageBox.Yes:
                    self.cloud.push_existing_local(self.db)
                    self.cloud.pull_all(self.db)
                else:
                    raise RuntimeError("Migração cancelada. O banco online continua vazio.")
            else:
                self.cloud.pull_all(self.db)
            self.cloud_online = True
            self.update_cloud_status()
            return True
        except Exception as exc:
            self.cloud_online = False
            self.update_cloud_status()
            QMessageBox.critical(
                self,
                "Supabase",
                "Não foi possível sincronizar o banco online.\n\n"
                f"{exc}\n\nExecute o arquivo supabase_setup.sql no SQL Editor do seu projeto antes de usar o aplicativo.",
            )
            return False

    def sync_cloud_now(self, show_message=True):
        try:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            self.cloud.pull_all(self.db)
            self.cloud_online = True
            self.update_cloud_status()
            self.refresh_all(sync_cloud=False)
            if show_message:
                QMessageBox.information(self, "Supabase", "Dados sincronizados com sucesso.")
        except Exception as exc:
            self.cloud_online = False
            self.update_cloud_status()
            if show_message:
                QMessageBox.critical(self, "Supabase", f"Falha na sincronização:\n\n{exc}")
        finally:
            QApplication.restoreOverrideCursor()

    def update_cloud_status(self):
        if hasattr(self, "cloud_status"):
            self.cloud_status.setText("● Online" if self.cloud_online else "● Offline")
            self.cloud_status.setProperty("online", self.cloud_online)
            self.cloud_status.style().unpolish(self.cloud_status)
            self.cloud_status.style().polish(self.cloud_status)

    def configure(self):
        # Mantido por compatibilidade com chamadas de versões anteriores.
        self.ensure_connection()
        if self.connected:
            self.refresh_all()

    def seed_legacy_profile(self):
        """Preserva o nome configurado em versões antigas como primeiro perfil do banco."""
        if not self.connected:
            return
        count = self.profile_db.query("SELECT COUNT(*) qty FROM users")[0]["qty"]
        if count:
            return
        name = (self.cfg.get("current_user") or "Administrador").strip()
        role = self.cfg.get("current_role") or "Administrador"
        username = f"legacy_{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
        uid = self.profile_db.execute(
            "INSERT INTO users (username,display_name,role,active,last_used_at) VALUES (%s,%s,%s,TRUE,CURRENT_TIMESTAMP) RETURNING id",
            (username, name, role),
            True,
        )
        self.cfg["current_user_id"] = uid
        self.cfg["current_user"] = name
        self.cfg["current_role"] = role
        save_config(self.cfg)

    def activate_profile(self, profile):
        if not profile:
            return
        self.cfg["current_user_id"] = profile.get("id")
        self.cfg["current_user"] = profile.get("display_name") or "Usuário"
        self.cfg["current_role"] = profile.get("role") or "Atendente"
        save_config(self.cfg)
        self.update_profile_ui()
        self.refresh_users()

    def choose_profile(self, startup=False):
        if not self.connected:
            return False
        dlg = ProfileSelectionDialog(self.profile_db, self.cfg.get("current_user", ""), self)
        if dlg.exec() and dlg.selected_profile:
            self.activate_profile(dlg.selected_profile)
            return True
        if startup and not self.cfg.get("current_user"):
            QMessageBox.warning(self, "Perfil", "Selecione ou crie um perfil antes de registrar alterações.")
        return False

    def create_new_profile(self):
        if not self.connected:
            return
        dlg = ProfileCreateDialog(self)
        if not dlg.exec():
            return
        name, role = dlg.data()
        existing = self.profile_db.query(
            "SELECT id,username,display_name,role,active,last_used_at FROM users WHERE LOWER(display_name)=LOWER(%s) LIMIT 1",
            (name,),
        )
        if existing:
            profile = existing[0]
            if not profile["active"]:
                self.profile_db.execute("UPDATE users SET active=TRUE, role=%s, last_used_at=CURRENT_TIMESTAMP WHERE id=%s", (role, profile["id"]))
                profile["active"] = True
                profile["role"] = role
            self.activate_profile(profile)
            QMessageBox.information(self, "Perfil", "Esse perfil já existia e foi ativado.")
            return
        username = f"profile_{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
        uid = self.profile_db.execute(
            "INSERT INTO users (username,display_name,role,active,last_used_at) VALUES (%s,%s,%s,TRUE,CURRENT_TIMESTAMP) RETURNING id",
            (username, name, role),
            True,
        )
        self.activate_profile({"id": uid, "display_name": name, "role": role})
        QMessageBox.information(self, "Perfil", f"Perfil “{name}” criado e selecionado.")

    def update_profile_ui(self):
        name = self.cfg.get("current_user", "Administrador")
        role = self.cfg.get("current_role", "Atendente")
        if hasattr(self, "top_user"):
            self.top_user.setText(name)
        if hasattr(self, "top_role"):
            self.top_role.setText(role)
        if hasattr(self, "home_greeting"):
            self.home_greeting.setText(f"Olá, {name}!  👋")
        self.refresh_static_pages()

    def refresh_users(self):
        if not self.connected or not hasattr(self, "users_table"):
            return
        rows = self.profile_db.query(
            "SELECT id,display_name,role,last_used_at,active FROM users ORDER BY active DESC, display_name"
        )
        current_id = self.cfg.get("current_user_id")
        self.users_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            status = "ATIVO AGORA" if row["id"] == current_id else ("Disponível" if row["active"] else "Inativo")
            values = [
                row["display_name"], row["role"] or "Atendente",
                row["last_used_at"].strftime("%d/%m/%Y %H:%M") if row["last_used_at"] else "-",
                status,
            ]
            for c, value in enumerate(values):
                item = QTableWidgetItem(str(value))
                item.setData(Qt.UserRole, row["id"])
                self.users_table.setItem(r, c, item)
        self.users_table.resizeRowsToContents()

    def activate_user_from_table(self):
        items = self.users_table.selectedItems() if hasattr(self, "users_table") else []
        if not items:
            return
        uid = items[0].data(Qt.UserRole)
        rows = self.profile_db.query(
            "SELECT id,username,display_name,role,active,last_used_at FROM users WHERE id=%s AND active=TRUE",
            (uid,),
        )
        if rows:
            self.profile_db.execute("UPDATE users SET last_used_at=CURRENT_TIMESTAMP WHERE id=%s", (uid,))
            self.activate_profile(rows[0])

    def test_connection(self):
        try:
            self.db.query("SELECT 1 ok")
            QMessageBox.information(
                self,
                "Banco local",
                f"Banco de {self.company_name} funcionando corretamente.\n\n{self.db_file}\n\nSupabase: reservado para a etapa final."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Banco local", f"Não foi possível abrir o banco local:\n\n{exc}")

    def create_backup(self):
        try:
            stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            prefix = "caminhos_de_luz" if self.company == "caminhos" else "funeraria_machado"
            destination = self.backup_dir / f"{prefix}_{stamp}.db"
            self.db.backup_to(destination)
            QMessageBox.information(self, "Backup", f"Backup criado com sucesso.\n\n{destination}")
        except Exception as exc:
            QMessageBox.critical(self, "Backup", f"Não foi possível criar o backup:\n\n{exc}")

    # ---------- Refresh ----------
    def refresh_all(self, sync_cloud=True):
        if not self.connected:
            self.refresh_static_pages()
            return
        try:
            if sync_cloud and self.cloud.authenticated:
                try:
                    self.cloud.pull_all(self.db)
                    self.cloud_online = True
                except Exception as cloud_exc:
                    self.cloud_online = False
                    self.cloud.last_error = str(cloud_exc)
                self.update_cloud_status()
            self.refresh_sidebar_folders()
            self.refresh_dashboard()
            self.refresh_attendance_table()
            if self.company == "caminhos":
                self.refresh_pet_table()
            self.refresh_calendar()
            self.refresh_finance()
            self.refresh_reports()
            self.refresh_users()
            self.refresh_static_pages()
        except Exception:
            # Mantém a interface responsiva caso ocorra algum erro temporário no banco local.
            pass

    def refresh_static_pages(self):
        if hasattr(self, "config_summary"):
            extra = (
                "\nCrematório Pet: banco/tabelas PET separados dos atendimentos humanos."
                if self.company == "caminhos" else ""
            )
            self.config_summary.setText(
                f"Empresa ativa: {self.company_name}\n"
                f"Modo: LOCAL (SQLite)\n"
                f"Banco ativo: {self.db_file}\n"
                f"Banco de perfis: {PROFILE_DB_FILE}\n"
                f"Perfil ativo: {self.cfg.get('current_user', 'Administrador')}\n"
                "Supabase: ainda não configurado nesta versão."
                f"{extra}"
            )
        if hasattr(self, "user_summary"):
            self.user_summary.setText(
                f"Perfil ativo: {self.cfg.get('current_user', 'Administrador')}  •  {self.cfg.get('current_role', 'Atendente')}\n"
                f"Empresa atual: {self.company_name}\n"
                "Criações, edições e pagamentos ficam vinculados ao perfil ativo."
            )

    def refresh_sidebar_folders(self):
        if not getattr(self, "sidebar_folders", None):
            return
        rows = self.db.query(
            """
            SELECT CAST(strftime('%Y', death_date) AS INTEGER) y,
                   CAST(strftime('%m', death_date) AS INTEGER) m,
                   COUNT(*) qty
            FROM attendances
            GROUP BY y, m
            ORDER BY y DESC, m
            """
        )
        self.sidebar_folders.clear()
        years = {}
        for row in rows:
            years.setdefault(row["y"], []).append((row["m"], row["qty"]))
        for y, months in years.items():
            total = sum(q for _, q in months)
            yi = QListWidgetItem(f"⌄  {y}                                      {total}")
            yi.setData(Qt.UserRole, (y, None))
            self.sidebar_folders.addItem(yi)
            for m, qty in months:
                mi = QListWidgetItem(f"     └  {MONTHS[m - 1]}                          {qty}")
                mi.setData(Qt.UserRole, (y, m))
                self.sidebar_folders.addItem(mi)

    def refresh_dashboard(self):
        if not self.connected or not hasattr(self, "recent"):
            return
        today = datetime.now()
        year = today.year
        month = today.month
        counts = self.db.query(
            """
            SELECT
                COALESCE(SUM(CASE WHEN CAST(strftime('%Y', death_date) AS INTEGER)=%s THEN 1 ELSE 0 END),0) AS year_count,
                COALESCE(SUM(CASE WHEN CAST(strftime('%Y', death_date) AS INTEGER)=%s AND CAST(strftime('%m', death_date) AS INTEGER)=%s THEN 1 ELSE 0 END),0) AS month_count,
                COALESCE(SUM(CASE WHEN death_date >= date('now','-29 days') THEN 1 ELSE 0 END),0) AS recent_count,
                COALESCE(SUM(CASE WHEN COALESCE(TRIM(notes),'') <> '' THEN 1 ELSE 0 END),0) AS notes_count
            FROM attendances
            """,
            (year, year, month),
        )[0]
        self.card_year.label.setText(f"{'Atendimentos humanos' if self.company == 'caminhos' else 'Atendimentos'} ({year})")
        self.card_year.set_data(counts["year_count"], "Total no ano")
        self.card_month.set_data(counts["month_count"], MONTHS[month - 1])
        self.card_recent.set_data(counts["recent_count"], "Novos atendimentos humanos" if self.company == "caminhos" else "Novos atendimentos")
        self.card_notes.set_data(counts["notes_count"], "Registros humanos com anotação" if self.company == "caminhos" else "Registros com anotação")

        where = []
        params = []
        query_text = self.home_search.text().strip() if hasattr(self, "home_search") else ""
        if query_text:
            like = f"%{query_text}%"
            where.append("(LOWER(a.deceased_name) LIKE LOWER(%s) OR LOWER(a.family_name) LIKE LOWER(%s) OR strftime('%d/%m/%Y', a.death_date) LIKE %s)")
            params.extend([like, like, like])
        if self.home_date.date() != self.home_date.minimumDate():
            where.append("a.death_date=%s")
            params.append(self.home_date.date().toPython())
        clause = (" WHERE " + " AND ".join(where)) if where else ""
        rows = self.db.query(
            f"""
            SELECT a.id, a.deceased_name, a.death_date, a.family_name, a.total_value,
                   COALESCE(SUM(p.amount), 0) AS paid
            FROM attendances a
            LEFT JOIN payments p ON p.attendance_id=a.id
            {clause}
            GROUP BY a.id
            ORDER BY a.death_date DESC, a.id DESC
            LIMIT 10
            """,
            params,
        )
        self.recent.setRowCount(len(rows))
        for r, row in enumerate(rows):
            total = Decimal(row["total_value"] or 0)
            paid = Decimal(row["paid"] or 0)
            status = "Pago" if total > 0 and paid >= total else "Em andamento"
            vals = [
                row["deceased_name"],
                row["death_date"].strftime("%d/%m/%Y"),
                row["family_name"],
                status,
            ]
            for c, value in enumerate(vals):
                item = QTableWidgetItem(str(value))
                item.setData(Qt.UserRole, row["id"])
                if c == 3:
                    item.setTextAlignment(Qt.AlignCenter)
                self.recent.setItem(r, c, item)
            self.recent.setCellWidget(r, 4, self.action_widget(row["id"]))
        self.recent.resizeRowsToContents()

    def refresh_attendance_table(self):
        if not self.connected or not hasattr(self, "att_table"):
            return
        where = []
        params = []
        search_text = self.att_search.text().strip()
        if search_text:
            like = f"%{search_text}%"
            where.append("(LOWER(a.deceased_name) LIKE LOWER(%s) OR LOWER(a.family_name) LIKE LOWER(%s) OR strftime('%d/%m/%Y', a.death_date) LIKE %s)")
            params.extend([like, like, like])
        if self.att_date.date() != self.att_date.minimumDate():
            where.append("a.death_date=%s")
            params.append(self.att_date.date().toPython())
        y, m = self.folder_filter
        if y:
            where.append("CAST(strftime('%Y', a.death_date) AS INTEGER)=%s")
            params.append(y)
        if m:
            where.append("CAST(strftime('%m', a.death_date) AS INTEGER)=%s")
            params.append(m)
        clause = (" WHERE " + " AND ".join(where)) if where else ""
        rows = self.db.query(
            f"""
            SELECT a.id, a.deceased_name, a.death_date, a.family_name, a.total_value,
                   COALESCE(SUM(p.amount), 0) AS paid
            FROM attendances a
            LEFT JOIN payments p ON p.attendance_id=a.id
            {clause}
            GROUP BY a.id
            ORDER BY a.death_date DESC, a.id DESC
            """,
            params,
        )
        if not y and not m:
            self.att_title.setText("Todos os atendimentos")
        self.att_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            total = Decimal(row["total_value"] or 0)
            paid = Decimal(row["paid"] or 0)
            status = "Pago" if total > 0 and paid >= total else "Em andamento"
            vals = [
                row["deceased_name"], row["death_date"].strftime("%d/%m/%Y"),
                row["family_name"], brl(total), status,
            ]
            for c, value in enumerate(vals):
                item = QTableWidgetItem(str(value))
                item.setData(Qt.UserRole, row["id"])
                self.att_table.setItem(r, c, item)
            self.att_table.setCellWidget(r, 5, self.action_widget(row["id"]))
        self.att_table.resizeRowsToContents()

    def refresh_pet_table(self):
        if self.company != "caminhos" or not self.connected or not hasattr(self, "pet_table"):
            return
        search_text = self.pet_search.text().strip() if hasattr(self, "pet_search") else ""
        params = []
        where = ""
        if search_text:
            like = f"%{search_text}%"
            where = (
                "WHERE LOWER(p.pet_name) LIKE LOWER(%s) "
                "OR LOWER(p.responsible_name) LIKE LOWER(%s) "
                "OR LOWER(COALESCE(p.species,'')) LIKE LOWER(%s) "
                "OR strftime('%d/%m/%Y', p.service_date) LIKE %s"
            )
            params = [like, like, like, like]
        rows = self.db.query(
            f"""
            SELECT p.id, p.pet_name, p.responsible_name, p.service_date, p.total_value,
                   COALESCE(SUM(pp.amount), 0) AS paid
            FROM pet_attendances p
            LEFT JOIN pet_payments pp ON pp.pet_attendance_id=p.id
            {where}
            GROUP BY p.id
            ORDER BY p.service_date DESC, p.id DESC
            """,
            params,
        )
        self.pet_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            total = Decimal(row["total_value"] or 0)
            paid = Decimal(row["paid"] or 0)
            balance = max(total - paid, Decimal("0"))
            date_value = row["service_date"]
            date_text = date_value.strftime("%d/%m/%Y") if hasattr(date_value, "strftime") else str(date_value)
            values = [
                row["pet_name"],
                row["responsible_name"],
                date_text,
                brl(total),
                brl(paid),
                brl(balance),
            ]
            for c, value in enumerate(values):
                item = QTableWidgetItem(str(value))
                item.setData(Qt.UserRole, row["id"])
                self.pet_table.setItem(r, c, item)
            self.pet_table.setCellWidget(r, 6, self.pet_action_widget(row["id"]))
        self.pet_table.resizeRowsToContents()

    def refresh_calendar(self):
        if not self.connected or not hasattr(self, "calendar"):
            return
        selected = self.calendar.selectedDate()
        self.calendar_title.setText(f"Atendimentos de {selected.toString('dd/MM/yyyy')}")
        rows = self.db.query(
            "SELECT id,deceased_name,family_name,death_time FROM attendances WHERE death_date=%s ORDER BY deceased_name",
            (selected.toPython(),),
        )
        if rows:
            self.calendar_hint.setText(f"{len(rows)} atendimento(s) encontrado(s) para esta data.")
        else:
            self.calendar_hint.setText("Nenhum atendimento registrado nesta data.")
        self.calendar_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [row["deceased_name"], row["family_name"], str(row["death_time"])[:5] if row["death_time"] else "-"]
            for c, value in enumerate(vals):
                item = QTableWidgetItem(str(value))
                item.setData(Qt.UserRole, row["id"])
                self.calendar_table.setItem(r, c, item)
            self.calendar_table.setCellWidget(r, 3, self.action_widget(row["id"], compact=True))
        self.calendar_table.resizeRowsToContents()

    def toggle_finance_values(self):
        self.finance_values_visible = not self.finance_values_visible
        if hasattr(self, "finance_eye_btn"):
            self.finance_eye_btn.setIcon(make_action_icon("◉" if self.finance_values_visible else "×", size=22))
            self.finance_eye_btn.setToolTip("Ocultar valores" if self.finance_values_visible else "Mostrar valores")
        self.refresh_finance()

    def refresh_finance(self):
        if not self.connected or not hasattr(self, "finance_table"):
            return
        received = self.db.query(
            "SELECT COALESCE(SUM(amount),0) total FROM payments WHERE strftime('%Y-%m',paid_at)=strftime('%Y-%m','now')"
        )[0]["total"]
        total_open = self.db.query(
            """
            SELECT COALESCE(SUM(MAX(a.total_value - COALESCE(p.paid,0), 0)),0) total
            FROM attendances a
            LEFT JOIN (SELECT attendance_id, SUM(amount) paid FROM payments GROUP BY attendance_id) p
              ON p.attendance_id=a.id
            """
        )[0]["total"]
        count30 = self.db.query(
            "SELECT COUNT(*) qty FROM payments WHERE created_at >= datetime('now','-30 days')"
        )[0]["qty"]
        hidden = "R$ ••••••"
        self.fin_received_month.set_data(brl(received) if self.finance_values_visible else hidden, "Pagamentos registrados")
        self.fin_open.set_data(brl(total_open) if self.finance_values_visible else hidden, "Saldo total a receber")
        self.fin_paid_count.set_data(count30, "Últimos 30 dias")

        rows = self.db.query(
            """
            SELECT p.created_at, p.paid_at, a.deceased_name, p.installment_number, p.amount,
                   p.receipt_number, p.note, p.registered_by
            FROM payments p
            JOIN attendances a ON a.id=p.attendance_id
            WHERE p.created_at >= datetime('now','-30 days')
            ORDER BY p.created_at DESC, p.id DESC
            """
        )
        self.finance_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [
                row["created_at"].strftime("%d/%m/%Y %H:%M") if row["created_at"] else "-",
                row["paid_at"].strftime("%d/%m/%Y"), row["deceased_name"],
                row["installment_number"], brl(row["amount"]) if self.finance_values_visible else "••••••",
                row["receipt_number"], row["note"] or "-", row["registered_by"] or "-"
            ]
            for c, value in enumerate(vals):
                self.finance_table.setItem(r, c, QTableWidgetItem(str(value)))
        self.finance_table.resizeRowsToContents()

    def refresh_reports(self):
        if not self.connected or not hasattr(self, "audit_table"):
            return

        def latest_action(action):
            rows = self.db.query(
                """
                SELECT l.created_at, l.username, l.details,
                       COALESCE(a.deceased_name, 'Registro removido') deceased_name
                FROM audit_log l
                LEFT JOIN attendances a ON a.id=l.attendance_id
                WHERE l.action=%s
                ORDER BY l.created_at DESC, l.id DESC
                LIMIT 1
                """,
                (action,),
            )
            return rows[0] if rows else None

        for action, card in (
            ("CRIADO", self.report_last_create),
            ("EDITADO", self.report_last_edit),
            ("EXCLUÍDO", self.report_last_delete),
        ):
            row = latest_action(action)
            if row:
                when = row["created_at"].strftime("%d/%m/%Y %H:%M") if row.get("created_at") else "-"
                card.set_data(row.get("username") or "-", f"{row.get('deceased_name') or '-'} • {when}")
            else:
                card.set_data("-", "Nenhuma movimentação")

        rows = self.db.query(
            """
            SELECT l.created_at, l.action, l.username, l.details,
                   COALESCE(a.deceased_name, 'Registro removido') deceased_name
            FROM audit_log l
            LEFT JOIN attendances a ON a.id=l.attendance_id
            ORDER BY l.created_at DESC, l.id DESC
            LIMIT 100
            """
        )
        self.audit_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [
                row["created_at"].strftime("%d/%m/%Y %H:%M") if row["created_at"] else "-",
                row["username"] or "-", row["action"], row["deceased_name"], row["details"] or "-"
            ]
            for c, value in enumerate(vals):
                self.audit_table.setItem(r, c, QTableWidgetItem(str(value)))
        self.audit_table.resizeRowsToContents()

    # ---------- Actions ----------
    def action_widget(self, aid, compact=False):
        wrap = QWidget()
        wrap.setObjectName("tableActionWrap")
        h = QHBoxLayout(wrap)
        h.setContentsMargins(4, 2, 4, 2)
        h.setSpacing(6)

        def build_btn(glyph, tooltip, obj, callback, kind="normal"):
            if self.company == "caminhos":
                if kind == "danger":
                    icon = make_action_icon(glyph, fg="#8d4d4d", bg="#f8e9e6", border="#e5c4be", size=20)
                else:
                    icon = make_action_icon(glyph, fg="#6f5847", bg="#f3ebe4", border="#d7c1ae", size=20)
            else:
                if kind == "danger":
                    icon = make_action_icon(glyph, fg="#ffd5db", bg="#3a1722", border="#8a3040", size=20)
                elif kind == "pay":
                    icon = make_action_icon(glyph, fg="#d9f3ff", bg="#0b3550", border="#245e83", size=20)
                else:
                    icon = make_action_icon(glyph, size=20)
            btn = QToolButton()
            btn.setIcon(icon)
            btn.setIconSize(QSize(18, 18))
            btn.setToolTip(tooltip)
            btn.setObjectName(obj)
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(callback)
            return btn

        view = build_btn("◉", "Visualizar", "tableAction", lambda: self.view_record(aid))
        pdf = build_btn("P", "Gerar PDF", "tableAction", lambda: self.generate_attendance_pdf(aid))
        edit = build_btn("✎", "Editar", "tableAction", lambda: self.edit_attendance(aid))
        h.addWidget(view)
        h.addWidget(pdf)
        h.addWidget(edit)
        if not compact:
            pay = build_btn("+", "Registrar pagamento", "tableAction", lambda: self.add_payment(aid), "pay")
            delete = build_btn("×", "Excluir", "dangerAction", lambda: self.delete_attendance(aid), "danger")
            h.addWidget(pay)
            h.addWidget(delete)
        return wrap

    def pet_action_widget(self, pet_id):
        wrap = QWidget()
        wrap.setObjectName("tableActionWrap")
        h = QHBoxLayout(wrap)
        h.setContentsMargins(4, 2, 4, 2)
        h.setSpacing(6)

        def build_btn(glyph, tooltip, obj, callback):
            if self.company == "caminhos":
                if obj == "dangerAction":
                    icon = make_action_icon(glyph, fg="#8d4d4d", bg="#f8e9e6", border="#e5c4be", size=20)
                else:
                    icon = make_action_icon(glyph, fg="#6f5847", bg="#f3ebe4", border="#d7c1ae", size=20)
            else:
                icon = make_action_icon(glyph, size=20)
            btn = QToolButton()
            btn.setIcon(icon)
            btn.setIconSize(QSize(18, 18))
            btn.setToolTip(tooltip)
            btn.setObjectName(obj)
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(callback)
            return btn

        view = build_btn("◉", "Visualizar", "tableAction", lambda: self.view_pet_record(pet_id))
        pdf = build_btn("P", "Gerar PDF PET", "tableAction", lambda: self.generate_pet_pdf(pet_id))
        edit = build_btn("✎", "Editar", "tableAction", lambda: self.edit_pet_attendance(pet_id))
        pay = build_btn("+", "Registrar pagamento PET", "tableAction", lambda: self.add_pet_payment(pet_id))
        delete = build_btn("×", "Excluir", "dangerAction", lambda: self.delete_pet_attendance(pet_id))
        for btn in (view, pdf, edit, pay, delete):
            h.addWidget(btn)
        return wrap

    def selected_id_from_table(self, table):
        items = table.selectedItems()
        return items[0].data(Qt.UserRole) if items else None

    def open_recent_selection(self):
        aid = self.selected_id_from_table(self.recent)
        if aid:
            self.view_record(aid)

    def open_att_selection(self):
        aid = self.selected_id_from_table(self.att_table)
        if aid:
            self.view_record(aid)

    def open_pet_selection(self):
        if not hasattr(self, "pet_table"):
            return
        pet_id = self.selected_id_from_table(self.pet_table)
        if pet_id:
            self.view_pet_record(pet_id)

    def open_excel_import(self):
        if not self.connected:
            self.ensure_connection()
            if not self.connected:
                return
        ExcelImportDialog(self).exec()

    def find_duplicate_attendance(self, record):
        death_date = record.get("death_date")
        name = normalize_person_name(record.get("deceased_name"))
        if not death_date or not name:
            return None
        rows = self.db.query(
            "SELECT id,deceased_name,death_date FROM attendances WHERE death_date=%s",
            (death_date,),
        )
        for row in rows:
            if normalize_person_name(row.get("deceased_name")) == name:
                return row
        return None

    def _move_import_file(self, path, destination_folder):
        path = Path(path)
        if not path.exists():
            return None
        target = unique_destination(destination_folder, path.name)
        shutil.move(str(path), str(target))
        return target

    def _log_excel_import(self, file_name, status, attendance_id=None, message=""):
        user = self.cfg.get("current_user", "Usuário")
        self.db.execute(
            "INSERT INTO excel_imports (file_name,attendance_id,status,message,imported_by) VALUES (%s,%s,%s,%s,%s)",
            (file_name, attendance_id, status, message, user),
        )

    def finish_excel_duplicate(self, path, record, duplicate):
        duplicate_id = duplicate.get("id") if duplicate else None
        message = f"Ignorado: {record.get('deceased_name')} em {record.get('death_date').strftime('%d/%m/%Y')} já estava cadastrado."
        self._log_excel_import(Path(path).name, "DUPLICADO", duplicate_id, message)
        self._move_import_file(path, IMPORT_DONE_DIR)

    def finish_excel_import_error(self, path, message):
        self._log_excel_import(Path(path).name, "ERRO", None, message)
        self._move_import_file(path, IMPORT_ERROR_DIR)

    def import_excel_attendance(self, path, record):
        duplicate = self.find_duplicate_attendance(record)
        if duplicate:
            self.finish_excel_duplicate(path, record, duplicate)
            return duplicate.get("id")

        user = self.cfg.get("current_user", "Usuário")
        aid = self.db.execute(
            """
            INSERT INTO attendances
            (deceased_name,deceased_cpf,deceased_rg,birth_date,age,death_date,death_place,death_time,
             family_name,family_cpf,family_rg,family_phone,family_address,deceased_address,wake_place,wake_time,
             burial_place,casket,ornamentation,wreath,staff,import_source,total_value,installments,notes,
             created_by,last_modified_by,last_modified_at)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,CURRENT_TIMESTAMP)
            RETURNING id
            """,
            (
                record.get("deceased_name"), record.get("deceased_cpf"), record.get("deceased_rg"),
                record.get("birth_date"), record.get("age"), record.get("death_date"), record.get("death_place"),
                record.get("death_time"), record.get("family_name") or "Não informado", record.get("family_cpf"),
                record.get("family_rg"), record.get("family_phone"), record.get("family_address"),
                record.get("deceased_address"), record.get("wake_place"), record.get("wake_time"),
                record.get("burial_place"), record.get("casket"), record.get("ornamentation"), record.get("wreath"),
                record.get("staff"), Path(path).name, record.get("total_value") or Decimal("0"),
                record.get("installments") or 1, record.get("notes") or "", user, user,
            ),
            True,
        )
        for payment in record.get("imported_payments") or []:
            self.db.execute(
                """
                INSERT OR IGNORE INTO payments
                (attendance_id,installment_number,amount,receipt_number,paid_at,registered_by,note)
                VALUES (%s,%s,%s,%s,%s,%s,%s)
                """,
                (
                    aid, payment.get("installment_number"), payment.get("amount"), payment.get("receipt_number"),
                    payment.get("paid_at"), user, payment.get("note") or "Importado do Excel",
                ),
            )
        self.audit(aid, "CRIADO", f"Atendimento importado do Excel por {user} • arquivo: {Path(path).name}")
        self._log_excel_import(Path(path).name, "IMPORTADO", aid, "Atendimento cadastrado com sucesso")
        self._move_import_file(path, IMPORT_DONE_DIR)
        return aid

    def view_record(self, aid):
        rows = self.db.query("SELECT * FROM attendances WHERE id=%s", (aid,))
        if not rows:
            return
        pays = self.db.query("SELECT * FROM payments WHERE attendance_id=%s ORDER BY installment_number", (aid,))
        audit_rows = self.db.query(
            "SELECT created_at,action,username,details FROM audit_log WHERE attendance_id=%s ORDER BY created_at DESC LIMIT 100",
            (aid,),
        )
        RecordDetailDialog(rows[0], pays, audit_rows, self, pdf_callback=lambda: self.generate_attendance_pdf(aid)).exec()

    @staticmethod
    def _safe_pdf_filename(value):
        raw = unicodedata.normalize("NFKD", str(value or "documento"))
        raw = "".join(ch for ch in raw if not unicodedata.combining(ch))
        raw = re.sub(r"[^A-Za-z0-9._-]+", "_", raw).strip("._-")
        return raw or "documento"

    def _pdf_save_path(self, folder_name, filename):
        folder = PDF_ROOT / folder_name
        folder.mkdir(parents=True, exist_ok=True)
        default_path = folder / filename
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            "Salvar PDF",
            str(default_path),
            "Documento PDF (*.pdf)",
        )
        if not chosen:
            return None
        path = Path(chosen)
        if path.suffix.lower() != ".pdf":
            path = path.with_suffix(".pdf")
        return path

    def generate_attendance_pdf(self, aid):
        rows = self.db.query("SELECT * FROM attendances WHERE id=%s", (aid,))
        if not rows:
            QMessageBox.warning(self, "PDF", "Atendimento não encontrado.")
            return
        attendance = rows[0]
        payments = self.db.query(
            "SELECT * FROM payments WHERE attendance_id=%s ORDER BY installment_number",
            (aid,),
        )
        options_dialog = PDFOptionsDialog("human", self.company, self)
        if not options_dialog.exec():
            return
        options = options_dialog.options()

        death_date = attendance.get("death_date")
        date_text = death_date.strftime("%d-%m-%Y") if hasattr(death_date, "strftime") else str(death_date or datetime.now().date()).replace("/", "-")
        safe_name = self._safe_pdf_filename(attendance.get("deceased_name") or f"Atendimento_{aid}")
        prefix = "Machado" if self.company == "machado" else "Caminhos_de_Luz"
        filename = f"{prefix}_{safe_name}_{date_text}.pdf"
        folder_name = "Funeraria Machado" if self.company == "machado" else "Caminhos de Luz/Atendimentos"
        output = self._pdf_save_path(folder_name, filename)
        if not output:
            return
        try:
            build_human_pdf(output, self.company, attendance, payments, options, ASSETS_DIR)
        except Exception as exc:
            QMessageBox.critical(self, "PDF", f"Não foi possível gerar o PDF.\n\n{exc}")
            return

        try:
            user = self.cfg.get("current_user", "Usuário")
            self.db.execute(
                "INSERT INTO audit_log (attendance_id,action,details,username) VALUES (%s,%s,%s,%s)",
                (aid, "PDF GERADO", f"PDF gerado: {output.name}", user),
            )
        except Exception:
            pass

        QMessageBox.information(self, "PDF gerado", f"Documento salvo em:\n{output}")
        if options.get("open_after"):
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(output)))

    def generate_pet_pdf(self, pet_id):
        if self.company != "caminhos":
            return
        rows = self.db.query("SELECT * FROM pet_attendances WHERE id=%s", (pet_id,))
        if not rows:
            QMessageBox.warning(self, "PDF PET", "Atendimento PET não encontrado.")
            return
        pet = rows[0]
        payments = self.db.query(
            "SELECT * FROM pet_payments WHERE pet_attendance_id=%s ORDER BY installment_number",
            (pet_id,),
        )
        options_dialog = PDFOptionsDialog("pet", "caminhos", self)
        if not options_dialog.exec():
            return
        options = options_dialog.options()

        service_date = pet.get("service_date")
        date_text = service_date.strftime("%d-%m-%Y") if hasattr(service_date, "strftime") else str(service_date or datetime.now().date()).replace("/", "-")
        safe_name = self._safe_pdf_filename(pet.get("pet_name") or f"PET_{pet_id}")
        filename = f"Crematorio_Pet_{safe_name}_{date_text}.pdf"
        output = self._pdf_save_path("Caminhos de Luz/Crematorio Pet", filename)
        if not output:
            return
        try:
            build_pet_pdf(output, pet, payments, options, ASSETS_DIR)
        except Exception as exc:
            QMessageBox.critical(self, "PDF PET", f"Não foi possível gerar o PDF.\n\n{exc}")
            return

        QMessageBox.information(self, "PDF PET gerado", f"Documento salvo em:\n{output}")
        if options.get("open_after"):
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(output)))

    def create_attendance(self):
        if not self.connected:
            self.ensure_connection()
            if not self.connected:
                return
        dlg = AttendanceDialog(parent=self)
        if not dlg.exec():
            return
        d = dlg.data()
        user = self.cfg.get("current_user", "Usuário")
        aid = self.db.execute(
            """
            INSERT INTO attendances
            (deceased_name,deceased_cpf,deceased_rg,birth_date,age,death_date,death_place,death_time,
             family_name,family_cpf,family_rg,family_phone,family_address,deceased_address,wake_place,wake_time,
             burial_place,casket,ornamentation,wreath,staff,import_source,total_value,installments,notes,
             created_by,last_modified_by,last_modified_at)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,CURRENT_TIMESTAMP)
            RETURNING id
            """,
            (
                d["deceased_name"], d["deceased_cpf"], d["deceased_rg"], d["birth_date"], d["age"], d["death_date"],
                d["death_place"], d["death_time"], d["family_name"], d["family_cpf"], d["family_rg"],
                d["family_phone"], d["family_address"], d["deceased_address"], d["wake_place"], d["wake_time"],
                d["burial_place"], d["casket"], d["ornamentation"], d["wreath"], d["staff"], d["import_source"],
                d["total_value"], d["installments"], d["notes"], user, user,
            ),
            True,
        )
        self.audit(aid, "CRIADO", f"Atendimento criado por {user} para {d['deceased_name']}")
        self.refresh_all()
        self.view_record(aid)

    def edit_attendance(self, aid):
        rows = self.db.query("SELECT * FROM attendances WHERE id=%s", (aid,))
        if not rows:
            return
        dlg = AttendanceDialog(rows[0], self)
        if not dlg.exec():
            return
        d = dlg.data()
        user = self.cfg.get("current_user", "Usuário")
        vals = [
            d["deceased_name"], d["deceased_cpf"], d["deceased_rg"], d["birth_date"], d["age"], d["death_date"],
            d["death_place"], d["death_time"], d["family_name"], d["family_cpf"], d["family_rg"],
            d["family_phone"], d["family_address"], d["deceased_address"], d["wake_place"], d["wake_time"],
            d["burial_place"], d["casket"], d["ornamentation"], d["wreath"], d["staff"], d["import_source"],
            d["total_value"], d["installments"], d["notes"], datetime.now(), user, aid,
        ]
        self.db.execute(
            """
            UPDATE attendances SET
            deceased_name=%s,deceased_cpf=%s,deceased_rg=%s,birth_date=%s,age=%s,death_date=%s,death_place=%s,death_time=%s,
            family_name=%s,family_cpf=%s,family_rg=%s,family_phone=%s,family_address=%s,deceased_address=%s,
            wake_place=%s,wake_time=%s,burial_place=%s,casket=%s,ornamentation=%s,wreath=%s,staff=%s,import_source=%s,
            total_value=%s,installments=%s,notes=%s,updated_at=%s,updated_by=%s WHERE id=%s
            """,
            vals,
        )
        self.audit(aid, "EDITADO", f"Dados do atendimento alterados por {user}")
        self.refresh_all()

    def delete_attendance(self, aid):
        row = self.db.query("SELECT deceased_name FROM attendances WHERE id=%s", (aid,))
        if not row:
            return
        name = row[0]["deceased_name"]
        if QMessageBox.question(
            self, "Excluir atendimento",
            f"Excluir o atendimento de {name}?\n\nPagamentos vinculados também serão excluídos."
        ) != QMessageBox.Yes:
            return
        user = self.cfg.get("current_user", "Usuário")
        self.audit(aid, "EXCLUÍDO", f"Atendimento de {name} excluído por {user}")
        self.db.execute("DELETE FROM attendances WHERE id=%s", (aid,))
        self.refresh_all()

    def add_payment(self, aid):
        a = self.db.query("SELECT total_value,installments FROM attendances WHERE id=%s", (aid,))[0]
        pays = self.db.query(
            "SELECT installment_number,COALESCE(SUM(amount),0) amount FROM payments WHERE attendance_id=%s GROUP BY installment_number ORDER BY installment_number",
            (aid,),
        )
        used = {p["installment_number"] for p in pays}
        total_installments = max(1, int(a["installments"] or 1))
        next_inst = next((i for i in range(1, total_installments + 1) if i not in used), len(used) + 1)
        suggested = Decimal(a["total_value"] or 0) / Decimal(total_installments)
        dlg = PaymentDialog(next_inst, suggested, self)
        if not dlg.exec():
            return
        inst, amount, receipt, paid_at, note = dlg.data()
        try:
            user = self.cfg.get("current_user", "Usuário")
            self.db.execute(
                "INSERT INTO payments (attendance_id,installment_number,amount,receipt_number,paid_at,registered_by,note) VALUES (%s,%s,%s,%s,%s,%s,%s)",
                (aid, inst, amount, receipt, paid_at, user, note),
            )
            note_part = f" Anotação: {note}" if note else ""
            self.audit(aid, "PAGAMENTO", f"Pagamento registrado por {user}. Parcela {inst}. Recibo {receipt}. Valor {brl(amount)}.{note_part}")
            self.refresh_all()
        except Exception as exc:
            QMessageBox.critical(self, "Pagamento não registrado", str(exc))

    def create_pet_attendance(self):
        if self.company != "caminhos":
            return
        if not self.connected:
            self.ensure_connection()
            if not self.connected:
                return
        dlg = PetAttendanceDialog(parent=self)
        if not dlg.exec():
            return
        d = dlg.data()
        user = self.cfg.get("current_user", "Usuário")
        pet_id = self.db.execute(
            """
            INSERT INTO pet_attendances
            (pet_name,species,breed,service_date,responsible_name,responsible_phone,
             total_value,installments,notes,created_by,updated_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            RETURNING id
            """,
            (
                d["pet_name"], d["species"], d["breed"], d["service_date"],
                d["responsible_name"], d["responsible_phone"], d["total_value"],
                d["installments"], d["notes"], user, user,
            ),
            True,
        )
        self.refresh_all(sync_cloud=False)
        self.view_pet_record(pet_id)

    def edit_pet_attendance(self, pet_id):
        if self.company != "caminhos":
            return
        rows = self.db.query("SELECT * FROM pet_attendances WHERE id=%s", (pet_id,))
        if not rows:
            return
        dlg = PetAttendanceDialog(rows[0], self)
        if not dlg.exec():
            return
        d = dlg.data()
        user = self.cfg.get("current_user", "Usuário")
        self.db.execute(
            """
            UPDATE pet_attendances SET
            pet_name=%s,species=%s,breed=%s,service_date=%s,responsible_name=%s,
            responsible_phone=%s,total_value=%s,installments=%s,notes=%s,
            updated_by=%s,updated_at=CURRENT_TIMESTAMP
            WHERE id=%s
            """,
            (
                d["pet_name"], d["species"], d["breed"], d["service_date"],
                d["responsible_name"], d["responsible_phone"], d["total_value"],
                d["installments"], d["notes"], user, pet_id,
            ),
        )
        self.refresh_all(sync_cloud=False)

    def delete_pet_attendance(self, pet_id):
        if self.company != "caminhos":
            return
        rows = self.db.query("SELECT pet_name FROM pet_attendances WHERE id=%s", (pet_id,))
        if not rows:
            return
        name = rows[0]["pet_name"]
        if QMessageBox.question(
            self,
            "Excluir atendimento PET",
            f"Excluir o atendimento PET de {name}?\n\nOs pagamentos PET vinculados também serão excluídos.",
        ) != QMessageBox.Yes:
            return
        self.db.execute("DELETE FROM pet_attendances WHERE id=%s", (pet_id,))
        self.refresh_all(sync_cloud=False)

    def add_pet_payment(self, pet_id):
        if self.company != "caminhos":
            return
        rows = self.db.query(
            "SELECT total_value,installments FROM pet_attendances WHERE id=%s",
            (pet_id,),
        )
        if not rows:
            return
        pet = rows[0]
        pays = self.db.query(
            """
            SELECT installment_number, amount
            FROM pet_payments
            WHERE pet_attendance_id=%s
            ORDER BY installment_number
            """,
            (pet_id,),
        )
        used = {int(p["installment_number"]) for p in pays}
        total_installments = max(1, int(pet["installments"] or 1))
        next_inst = next(
            (i for i in range(1, total_installments + 1) if i not in used),
            len(used) + 1,
        )
        total = Decimal(pet["total_value"] or 0)
        already_paid = sum((Decimal(p["amount"] or 0) for p in pays), Decimal("0"))
        remaining = max(total - already_paid, Decimal("0"))
        remaining_slots = max(total_installments - len(used), 1)
        suggested = remaining / Decimal(remaining_slots) if remaining > 0 else Decimal("0.01")

        dlg = PaymentDialog(next_inst, suggested, self, pet=True)
        if not dlg.exec():
            return
        inst, amount, receipt, paid_at, note = dlg.data()
        user = self.cfg.get("current_user", "Usuário")
        try:
            self.db.execute(
                """
                INSERT INTO pet_payments
                (pet_attendance_id,installment_number,amount,receipt_number,paid_at,registered_by,note)
                VALUES (%s,%s,%s,%s,%s,%s,%s)
                """,
                (pet_id, inst, amount, receipt, paid_at, user, note),
            )
            self.refresh_all(sync_cloud=False)
        except Exception as exc:
            QMessageBox.critical(self, "Pagamento PET não registrado", str(exc))

    def view_pet_record(self, pet_id):
        if self.company != "caminhos":
            return
        rows = self.db.query("SELECT * FROM pet_attendances WHERE id=%s", (pet_id,))
        if not rows:
            return
        pet = rows[0]
        pays = self.db.query(
            """
            SELECT installment_number,amount,receipt_number,paid_at,registered_by,note
            FROM pet_payments
            WHERE pet_attendance_id=%s
            ORDER BY paid_at DESC, id DESC
            """,
            (pet_id,),
        )

        dlg = QDialog(self)
        dlg.setObjectName("dialog")
        dlg.setWindowTitle(f"Atendimento PET — {pet['pet_name']}")
        dlg.resize(760, 690)
        root = QVBoxLayout(dlg)
        root.setContentsMargins(24, 22, 24, 22)
        root.setSpacing(13)

        title = QLabel(pet["pet_name"])
        title.setObjectName("dialogTitle")
        root.addWidget(title)

        subtitle_parts = [pet.get("species") or "PET"]
        if pet.get("breed"):
            subtitle_parts.append(pet["breed"])
        subtitle_parts.append(f"Responsável: {pet['responsible_name']}")
        subtitle = QLabel("  •  ".join(subtitle_parts))
        subtitle.setObjectName("muted")
        subtitle.setWordWrap(True)
        root.addWidget(subtitle)

        info_card = QFrame()
        info_card.setObjectName("card")
        form = QFormLayout(info_card)
        form.setContentsMargins(18, 16, 18, 16)
        form.setSpacing(10)
        service_date = pet.get("service_date")
        service_text = service_date.strftime("%d/%m/%Y") if hasattr(service_date, "strftime") else str(service_date)
        total = Decimal(pet.get("total_value") or 0)
        paid = sum((Decimal(p["amount"] or 0) for p in pays), Decimal("0"))
        balance = max(total - paid, Decimal("0"))
        form.addRow("Data do atendimento", QLabel(service_text))
        form.addRow("Responsável", QLabel(pet.get("responsible_name") or "-"))
        form.addRow("Telefone", QLabel(pet.get("responsible_phone") or "-"))
        form.addRow("Valor total", QLabel(brl(total)))
        form.addRow("Total pago", QLabel(brl(paid)))
        form.addRow("Saldo", QLabel(brl(balance)))
        form.addRow("Parcelas previstas", QLabel(str(pet.get("installments") or 1)))
        root.addWidget(info_card)

        notes_card = QFrame()
        notes_card.setObjectName("card")
        nv = QVBoxLayout(notes_card)
        nv.setContentsMargins(18, 14, 18, 14)
        nt = QLabel("Observações")
        nt.setObjectName("section")
        nv.addWidget(nt)
        notes = QLabel(pet.get("notes") or "Nenhuma observação registrada.")
        notes.setWordWrap(True)
        notes.setObjectName("muted")
        nv.addWidget(notes)
        root.addWidget(notes_card)

        payments_card = QFrame()
        payments_card.setObjectName("card")
        pv = QVBoxLayout(payments_card)
        pv.setContentsMargins(16, 14, 16, 14)
        pt = QLabel("Pagamentos PET")
        pt.setObjectName("section")
        pv.addWidget(pt)
        table = QTableWidget()
        setup_table(table, ["Parcela", "Valor", "Recibo", "Data", "Registrado por", "Observação"])
        table.setRowCount(len(pays))
        for r, payment in enumerate(pays):
            paid_at = payment.get("paid_at")
            paid_text = paid_at.strftime("%d/%m/%Y") if hasattr(paid_at, "strftime") else str(paid_at)
            vals = [
                payment.get("installment_number"),
                brl(payment.get("amount") or 0),
                payment.get("receipt_number") or "-",
                paid_text,
                payment.get("registered_by") or "-",
                payment.get("note") or "-",
            ]
            for c, value in enumerate(vals):
                table.setItem(r, c, QTableWidgetItem(str(value)))
        table.horizontalHeader().setSectionResizeMode(5, QHeaderView.Stretch)
        table.resizeRowsToContents()
        pv.addWidget(table)
        root.addWidget(payments_card, 1)

        actions = QHBoxLayout()
        pdf_btn = QPushButton("Gerar PDF")
        pdf_btn.setObjectName("petPrimary")
        pdf_btn.clicked.connect(lambda: self.generate_pet_pdf(pet_id))
        edit = QPushButton("Editar cadastro")
        edit.clicked.connect(lambda: (dlg.accept(), self.edit_pet_attendance(pet_id)))
        pay = QPushButton("＋ Registrar pagamento")
        pay.setObjectName("petPrimary")
        pay.clicked.connect(lambda: (dlg.accept(), self.add_pet_payment(pet_id)))
        close = QPushButton("Fechar")
        close.clicked.connect(dlg.accept)
        actions.addWidget(pdf_btn)
        actions.addWidget(edit)
        actions.addWidget(pay)
        actions.addStretch()
        actions.addWidget(close)
        root.addLayout(actions)
        dlg.exec()

    def audit(self, aid, action, details):
        user = self.cfg.get("current_user", "Usuário")
        self.db.execute(
            "INSERT INTO audit_log (attendance_id,action,details,username) VALUES (%s,%s,%s,%s)",
            (aid, action, details, user),
        )
        if aid and action != "EXCLUÍDO":
            self.db.execute(
                "UPDATE attendances SET last_modified_by=%s,last_modified_at=CURRENT_TIMESTAMP WHERE id=%s",
                (user, aid),
            )

    def clear_attendance_filters(self):
        self.folder_filter = (None, None)
        self.att_search.clear()
        self.att_date.setDate(self.att_date.minimumDate())
        self.att_title.setText("Todos os atendimentos")
        self.refresh_attendance_table()


def apply_style_machado(app):
    app.setStyle('Fusion')
    app.setFont(QFont("Segoe UI", 10))
    app.setStyleSheet("""
        * { outline: none; }
        QWidget {
            background: #061629;
            color: #dbe8f7;
            font-family: 'Segoe UI';
            font-size: 13px;
        }
        QLabel { background: transparent; border: none; }
        QWidget#tableActionWrap { background: transparent; border: none; }
        QMainWindow, QDialog#dialog { background: #061629; }
        QDialog#attendanceDrawer {
            background: #06182b;
            border: 1px solid #173a5b;
            border-radius: 12px;
        }

        QFrame#sidebar {
            background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #06192d, stop:1 #051425);
            border-right: 1px solid #12304c;
        }
        QLabel#logo {
            color: #f2f7fd;
            font-family: 'Segoe UI Semibold';
            font-size: 16px;
            letter-spacing: 1px;
            padding: 0;
        }
        QLabel#logoSub {
            color: #7f99b7;
            font-size: 7px;
            letter-spacing: 1px;
            padding: 2px 0 0 0;
        }
        QLabel#brandIcon { background: transparent; border: none; }
        QScrollArea#sidebarScroll, QWidget#drawerContent { background: transparent; border: none; }
        QLabel#sideSection {
            color: #8298b3;
            font-size: 10px;
            padding: 8px 10px 3px 10px;
            letter-spacing: 1px;
        }
        QFrame#sidebarSeparator { background: #12304c; border: none; }
        QPushButton#sideNav {
            color: #cfdeef;
            background: transparent;
            border: 1px solid transparent;
            text-align: left;
            padding: 10px 12px;
            border-radius: 12px;
            min-height: 22px;
            font-size: 14px;
        }
        QPushButton#sideNav:hover { background: #0b2742; color: white; border: 1px solid #18466d; }
        QPushButton#sideNav[active="true"] {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #0a55bd, stop:1 #0b68df);
            color: #ffffff;
            border: 1px solid #3d8fff;
        }
        QListWidget#folderList {
            background: transparent;
            border: none;
            color: #c8d8e9;
            padding: 2px;
        }
        QListWidget#folderList::item {
            min-height: 24px;
            padding: 2px 5px;
            border-radius: 5px;
        }
        QListWidget#folderList::item:hover { background: #0b2742; }
        QListWidget#folderList::item:selected { background: #11395e; color: white; }
        QDialog#profileDialog { background: #061629; }
        QFrame#profileHero {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #0a315b, stop:1 #071e38);
            border: 1px solid #1a527f;
            border-radius: 16px;
        }
        QLabel#profileHeroMark {
            background: #0875f5;
            color: white;
            border: 1px solid #4aa0ff;
            border-radius: 14px;
            font-family: 'Segoe UI Semibold';
            font-size: 23px;
        }
        QLabel#profileHeroTitle { color: white; font-family: 'Segoe UI Semibold'; font-size: 22px; }
        QLabel#profileHeroSub { color: #a9c3dd; font-size: 11px; }
        QLabel#profileSecurity {
            background: #082943;
            color: #83d8b0;
            border: 1px solid #17533c;
            border-radius: 9px;
            padding: 5px 9px;
            font-size: 10px;
        }
        QFrame#profileCard {
            background: #07182b;
            border: 1px solid #173754;
            border-radius: 14px;
        }
        QPushButton#secondaryAction {
            background: #0a223b;
            border: 1px solid #24527c;
            color: #d9e8f8;
            padding: 10px 14px;
        }
        QToolButton#valueToggle {
            background: #0a223b;
            border: 1px solid #24527c;
            border-radius: 10px;
            padding: 7px;
            min-width: 34px;
            min-height: 34px;
        }
        QToolButton#valueToggle:hover { background: #0d3153; border-color: #3d83bd; }

        QListWidget#profileList {
            background: transparent;
            border: none;
            padding: 2px;
            color: #dbe8f7;
        }
        QListWidget#profileList::item {
            min-height: 62px;
            padding: 9px 12px;
            border-radius: 11px;
            border: 1px solid #173754;
            background: #081d33;
        }
        QListWidget#profileList::item:hover { background: #0b2946; border-color: #2b5d88; }
        QListWidget#profileList::item:selected { background: #0d3a65; border: 1px solid #2f8cff; color: white; }

        QFrame#topbar {
            background: #061629;
            border-bottom: 1px solid #12304c;
        }
        QLabel#menuGlyph { color: #d5e4f5; font-size: 24px; font-family: 'Segoe UI Semibold'; }
        QLineEdit#topSearch {
            background: #081b30;
            border: 1px solid #1a4467;
            border-radius: 12px;
            padding: 10px 14px;
            color: #dce8f6;
        }
        QPushButton#topBackButton {
            background: #0a223b;
            border: 1px solid #24527c;
            border-radius: 10px;
            padding: 8px 12px;
            color: #dce8f6;
            font-family: 'Segoe UI Semibold';
        }
        QPushButton#topBackButton:hover { background: #0d3153; border-color: #3d83bd; }
        QToolButton#topIcon {
            background: transparent;
            border: none;
            color: #dbe9f8;
            font-size: 18px;
            padding: 6px;
        }
        QLabel#avatar {
            background: #0c2945;
            border: 1px solid #284763;
            border-radius: 16px;
            min-width: 32px;
            max-width: 32px;
            min-height: 32px;
            max-height: 32px;
            qproperty-alignment: AlignCenter;
            color: #cce2fb;
        }
        QLabel#topUser { color: #edf5ff; font-size: 12px; }
        QLabel#topRole { color: #7188a2; font-size: 9px; }
        QLabel#cloudStatus {
            color: #ff8b94;
            background: #2b1521;
            border: 1px solid #6e2f40;
            border-radius: 9px;
            padding: 4px 8px;
            font-size: 10px;
        }
        QLabel#cloudStatus[online="true"] {
            color: #aaf4c8;
            background: #0f2d24;
            border: 1px solid #296a50;
        }

        QLabel#pageTitle {
            color: #f1f6fd;
            font-family: 'Segoe UI Semibold';
            font-size: 22px;
        }
        QLabel#dialogTitle {
            color: #f3f7fd;
            font-family: 'Segoe UI Semibold';
            font-size: 20px;
        }
        QLabel#backGlyph { color: #d7e5f4; font-size: 22px; }
        QLabel#muted { color: #8ea4bd; }
        QLabel#section {
            color: #edf4fc;
            font-family: 'Segoe UI Semibold';
            font-size: 15px;
        }
        QLabel#fieldLabel { color: #c9d9ea; font-size: 11px; }
        QLabel#fieldLabelRequired { color: #dce9f7; font-size: 11px; }

        QFrame#card, QFrame#formCard, QFrame#metricCard {
            background: #081d33;
            border: 1px solid #173754;
            border-radius: 14px;
        }
        QFrame#metricCard:hover { border: 1px solid #24527c; }
        QLabel#metricIcon {
            background: #082c56;
            border: 1px solid #0b5aaa;
            border-radius: 9px;
            color: #2490ff;
            font-size: 18px;
        }
        QLabel#metricLabel { color: #93a9c0; font-size: 10px; }
        QLabel#metricValue {
            color: #f4f8fd;
            font-family: 'Segoe UI Semibold';
            font-size: 17px;
        }
        QLabel#metricHint { color: #6f879f; font-size: 9px; }
        QLabel#infoBox {
            background: #07182b;
            color: #b8cbe0;
            border: 1px solid #173754;
            border-radius: 7px;
            padding: 10px;
        }
        QPushButton#companyCard, QToolButton#companyCard {
            background: #081d33;
            color: #e8f1fb;
            border: 1px solid #1b466a;
            border-radius: 18px;
            padding: 22px;
            font-family: 'Segoe UI Semibold';
            font-size: 16px;
        }
        QPushButton#companyCard:hover, QToolButton#companyCard:hover {
            background: #0b2946;
            border: 2px solid #2f8cff;
        }
        QToolButton#companyCard {
            qproperty-toolButtonStyle: ToolButtonTextUnderIcon;
        }

        QToolButton#stepDot {
            background: #132a44;
            border: 1px solid #1d3b59;
            border-radius: 19px;
            color: #a7bbcf;
            font-family: 'Segoe UI Semibold';
            font-size: 13px;
        }
        QToolButton#stepDot:hover { border-color: #147cff; color: white; background: #0d3155; }
        QToolButton#stepDot[active="true"] {
            background: #082c55;
            border: 1px solid #0780ff;
            color: white;
        }
        QPushButton#stepTab {
            background: transparent;
            border: none;
            color: #8ea4bd;
            padding: 1px 4px;
            font-size: 10px;
        }
        QPushButton#stepTab:hover { color: #ffffff; background: transparent; border: none; }
        QPushButton#stepTab[active="true"] { color: #ffffff; background: transparent; border: none; }
        QFrame#stepLine { background: #173754; border: none; }
        QFrame#drawerDivider { background: #12304c; border: none; }
        QLabel#drawerHint { color: #6f8aa5; font-size: 9px; }
        QLabel#drawerTip {
            background: #071a2e;
            color: #8da7c0;
            border: 1px solid #143652;
            border-radius: 7px;
            padding: 10px;
        }
        QToolButton#drawerClose {
            background: transparent;
            color: #aabed3;
            border: none;
            font-size: 24px;
            min-width: 32px;
            min-height: 32px;
        }
        QToolButton#drawerClose:hover { color: white; background: #102b45; border-radius: 6px; }

        QFrame#detailHero {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #0a2f59, stop:1 #072240);
            border: 1px solid #174d7b;
            border-radius: 14px;
        }
        QLabel#detailHeroAvatar {
            background: #0d6df1;
            border: 1px solid #5aa5ff;
            border-radius: 20px;
            color: white;
            font-family: 'Segoe UI Semibold';
            font-size: 20px;
        }
        QLabel#detailHeroTitle { color: white; font-family: 'Segoe UI Semibold'; font-size: 22px; }
        QLabel#detailHeroSub { color: #c5def8; font-size: 11px; }
        QLabel#detailStatusChip, QLabel#detailStatusChipPaid {
            padding: 6px 10px;
            border-radius: 10px;
            font-family: 'Segoe UI Semibold';
            font-size: 11px;
        }
        QLabel#detailStatusChip {
            background: rgba(132, 42, 58, 0.35);
            color: #ffd2d8;
            border: 1px solid #a03c4f;
        }
        QLabel#detailStatusChipPaid {
            background: rgba(31, 117, 80, 0.35);
            color: #d6ffe4;
            border: 1px solid #2d8b61;
        }
        QFrame#detailMiniStat {
            background: rgba(3, 18, 34, 0.22);
            border: 1px solid #2b5f8d;
            border-radius: 10px;
        }
        QLabel#detailMiniLabel { color: #b9d4ee; font-size: 10px; }
        QLabel#detailMiniValue { color: white; font-family: 'Segoe UI Semibold'; font-size: 15px; }
        QFrame#detailFieldCell {
            background: #07182b;
            border: 1px solid #133756;
            border-radius: 12px;
        }
        QLabel#detailGridLabel { color: #86a1bc; font-size: 10px; }
        QLabel#detailGridValue { color: #f4f8fd; font-family: 'Segoe UI Semibold'; font-size: 13px; }
        QFrame#detailTabsBar {
            background: #081d33;
            border: 1px solid #173754;
            border-radius: 12px;
        }
        QPushButton#detailTab {
            background: transparent;
            border: none;
            color: #8ea4bd;
            border-radius: 9px;
            padding: 8px 7px;
            font-size: 10px;
        }
        QPushButton#detailTab:hover { background: #0b2742; color: white; }
        QPushButton#detailTab[active="true"] { background: #edf4fc; color: #0a2f59; font-family: 'Segoe UI Semibold'; }
        QFrame#detailInfoRow {
            background: #07182b;
            border: 1px solid #12304a;
            border-radius: 10px;
        }
        QLabel#detailInfoIcon {
            background: #0b2d50;
            border: 1px solid #15456f;
            border-radius: 14px;
            color: #d9ebff;
            font-size: 13px;
        }
        QLabel#detailInfoLabel { color: #90a7c0; font-size: 10px; }
        QLabel#detailInfoValue { color: #f0f6fd; font-family: 'Segoe UI Semibold'; font-size: 13px; }

        QPushButton {
            background: #0a223b;
            color: #d8e7f7;
            border: 1px solid #1a3a58;
            border-radius: 7px;
            padding: 9px 13px;
        }
        QPushButton:hover { background: #0d2d4d; border-color: #2c5c86; }
        QPushButton#primary {
            background: #0868e8;
            color: white;
            border: 1px solid #147cff;
            font-family: 'Segoe UI Semibold';
        }
        QPushButton#primary:hover { background: #0875ff; }

        QToolButton#tableAction, QToolButton#dangerAction {
            background: transparent;
            border: none;
            color: #9fc6ef;
            padding: 4px;
            min-width: 28px;
            min-height: 28px;
        }
        QToolButton#tableAction:hover { color: white; background: #0d3153; border-radius: 8px; }
        QToolButton#dangerAction { color: #ff5e6c; }
        QToolButton#dangerAction:hover { background: #3a1722; border-radius: 8px; }

        QLineEdit, QDateEdit, QTimeEdit, QSpinBox, QDoubleSpinBox, QTextEdit {
            background: #091e34;
            color: #dbe8f7;
            border: 1px solid #24435f;
            border-radius: 10px;
            padding: 9px 11px;
            selection-background-color: #0b65d8;
        }
        QLineEdit:focus, QDateEdit:focus, QTimeEdit:focus, QSpinBox:focus,
        QDoubleSpinBox:focus, QTextEdit:focus { border: 1px solid #0d79f2; }
        QLineEdit::placeholder, QTextEdit::placeholder { color: #617a94; }

        QTableWidget {
            background: #081d33;
            alternate-background-color: #081d33;
            border: 1px solid #153452;
            border-radius: 12px;
            gridline-color: #14304b;
            color: #d9e6f5;
        }
        QTableWidget::item {
            border-bottom: 1px solid #12304a;
            padding: 10px 8px;
        }
        QTableWidget::item:selected { background: #0d3155; color: white; }
        QHeaderView::section {
            background: #0a2139;
            color: #9fb3c8;
            border: none;
            border-bottom: 1px solid #173754;
            padding: 11px 8px;
            font-size: 10px;
            font-family: 'Segoe UI Semibold';
        }

        QCalendarWidget QWidget { alternate-background-color: #0a223b; }
        QCalendarWidget QAbstractItemView:enabled {
            color: #d7e5f5;
            background: #081d33;
            selection-background-color: #0868e8;
            selection-color: white;
        }
        QCalendarWidget QToolButton {
            color: #e6f0fb;
            background: transparent;
            border: none;
        }
        QCalendarWidget QSpinBox {
            background: #091e34;
            color: white;
        }

        QScrollArea { background: transparent; border: none; }
        QScrollBar:vertical {
            background: #07182b;
            width: 8px;
            margin: 0;
        }
        QScrollBar::handle:vertical {
            background: #284762;
            min-height: 30px;
            border-radius: 4px;
        }
        QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
        QScrollBar:horizontal {
            background: #07182b;
            height: 8px;
        }
        QScrollBar::handle:horizontal {
            background: #284762;
            min-width: 30px;
            border-radius: 4px;
        }
        QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }

        QMessageBox, QDialogButtonBox { background: #061629; }
    """)


def apply_style_caminhos(app):
    app.setStyle("Fusion")
    app.setFont(QFont("Segoe UI", 10))
    app.setStyleSheet("""
        * { outline: none; }
        QWidget {
            background: #fbf8f4;
            color: #5b4b40;
            font-family: 'Segoe UI';
            font-size: 13px;
        }
        QLabel { background: transparent; border: none; }
        QWidget#tableActionWrap { background: transparent; border: none; }
        QMainWindow, QDialog#dialog, QDialog#companyDialog { background: #fbf8f4; }
        QDialog#attendanceDrawer {
            background: #fffdf9;
            border: 1px solid #ddcdbf;
            border-radius: 12px;
        }

        QFrame#sidebar {
            background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                        stop:0 #f7f0e9, stop:1 #efe4da);
            border-right: 1px solid #dccbbb;
        }
        QLabel#logo {
            color: #5c493b;
            font-family: 'Segoe UI Semibold';
            font-size: 16px;
            letter-spacing: 1px;
            padding: 0;
        }
        QLabel#logoSub {
            color: #9a7f6b;
            font-size: 7px;
            letter-spacing: 1px;
            padding: 2px 0 0 0;
        }
        QLabel#brandIcon { background: transparent; border: none; }
        QScrollArea#sidebarScroll, QWidget#drawerContent { background: transparent; border: none; }
        QFrame#sidebarSeparator { background: #ddcdbf; border: none; }

        QPushButton#sideNav {
            color: #6d594a;
            background: transparent;
            border: 1px solid transparent;
            text-align: left;
            padding: 10px 12px;
            border-radius: 12px;
            min-height: 22px;
            font-size: 14px;
        }
        QPushButton#sideNav:hover {
            background: #fffaf5;
            color: #594538;
            border: 1px solid #dcc4af;
        }
        QPushButton#sideNav[active="true"] {
            background: #c9ad95;
            color: #fffdf9;
            border: 1px solid #b99577;
        }

        QFrame#topbar {
            background: #fffdf9;
            border-bottom: 1px solid #e4d7cc;
        }
        QLabel#menuGlyph { color: #7a6250; font-size: 24px; font-family: 'Segoe UI Semibold'; }
        QLineEdit#topSearch {
            background: #ffffff;
            border: 1px solid #ddcbbb;
            border-radius: 12px;
            padding: 10px 14px;
            color: #5b4b40;
        }
        QPushButton#topBackButton {
            background: #f4ece5;
            color: #685547;
            border: 1px solid #d7c4b4;
            border-radius: 10px;
            padding: 8px 12px;
            font-family: 'Segoe UI Semibold';
        }
        QPushButton#topBackButton:hover { background: #eee1d6; border-color: #c8aa91; }
        QToolButton#topIcon {
            background: transparent;
            border: none;
            color: #806855;
            font-size: 18px;
            padding: 6px;
        }
        QLabel#avatar {
            background: #efe3d8;
            border: 1px solid #d8c1ae;
            border-radius: 16px;
            min-width: 32px;
            max-width: 32px;
            min-height: 32px;
            max-height: 32px;
            qproperty-alignment: AlignCenter;
            color: #725b49;
        }
        QLabel#topUser { color: #59483c; font-size: 12px; }
        QLabel#topRole { color: #a08773; font-size: 9px; }
        QLabel#cloudStatus {
            color: #6f665d;
            background: #f1ebe5;
            border: 1px solid #d8cabc;
            border-radius: 9px;
            padding: 4px 8px;
            font-size: 10px;
        }

        QLabel#pageTitle, QLabel#dialogTitle {
            color: #57463a;
            font-family: 'Segoe UI Semibold';
        }
        QLabel#pageTitle { font-size: 22px; }
        QLabel#dialogTitle { font-size: 20px; }
        QLabel#muted { color: #927c6b; }
        QLabel#section {
            color: #604c3e;
            font-family: 'Segoe UI Semibold';
            font-size: 15px;
        }
        QLabel#fieldLabel, QLabel#fieldLabelRequired { color: #715d4d; font-size: 11px; }

        QFrame#card, QFrame#formCard, QFrame#metricCard, QFrame#profileCard {
            background: #fffdf9;
            border: 1px solid #e1d3c6;
            border-radius: 14px;
        }
        QFrame#metricCard:hover { border: 1px solid #c9ad95; }
        QLabel#metricIcon {
            background: #f0e3d7;
            border: 1px solid #d5bba4;
            border-radius: 9px;
            color: #8a6d57;
            font-size: 18px;
        }
        QLabel#metricLabel { color: #9a8170; font-size: 10px; }
        QLabel#metricValue {
            color: #58473b;
            font-family: 'Segoe UI Semibold';
            font-size: 17px;
        }
        QLabel#metricHint { color: #a58d7c; font-size: 9px; }
        QLabel#infoBox {
            background: #f8f1ea;
            color: #756050;
            border: 1px solid #dfcfc1;
            border-radius: 8px;
            padding: 10px;
        }

        QFrame#profileHero {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                        stop:0 #ead9ca, stop:1 #f7efe7);
            border: 1px solid #d2baa5;
            border-radius: 16px;
        }
        QLabel#profileHeroMark {
            background: #b99a80;
            color: white;
            border: 1px solid #a9876b;
            border-radius: 14px;
            font-family: 'Segoe UI Semibold';
            font-size: 23px;
        }
        QLabel#profileHeroTitle { color: #57463a; font-family: 'Segoe UI Semibold'; font-size: 22px; }
        QLabel#profileHeroSub { color: #866f5f; font-size: 11px; }
        QLabel#profileSecurity {
            background: #eef3eb;
            color: #64755c;
            border: 1px solid #cdd9c8;
            border-radius: 9px;
            padding: 5px 9px;
            font-size: 10px;
        }
        QListWidget#profileList {
            background: transparent;
            border: none;
            padding: 2px;
            color: #5b4b40;
        }
        QListWidget#profileList::item {
            min-height: 62px;
            padding: 9px 12px;
            border-radius: 11px;
            border: 1px solid #e0d1c4;
            background: #fffdf9;
        }
        QListWidget#profileList::item:hover { background: #f7eee6; border-color: #d2bca8; }
        QListWidget#profileList::item:selected { background: #e8d7c8; border: 1px solid #b99577; color: #4f3e33; }

        QPushButton#companyCard, QToolButton#companyCard {
            background: #fffdf9;
            color: #644f40;
            border: 1px solid #d9c5b4;
            border-radius: 18px;
            padding: 22px;
            font-family: 'Segoe UI Semibold';
            font-size: 16px;
        }
        QPushButton#companyCard:hover, QToolButton#companyCard:hover {
            background: #f4e9df;
            border: 2px solid #b99577;
        }
        QToolButton#companyCard {
            qproperty-toolButtonStyle: ToolButtonTextUnderIcon;
        }

        QPushButton {
            background: #f4ece5;
            color: #685547;
            border: 1px solid #d7c4b4;
            border-radius: 8px;
            padding: 9px 13px;
        }
        QPushButton:hover { background: #eee1d6; border-color: #c8aa91; }
        QPushButton#primary {
            background: #b99577;
            color: #ffffff;
            border: 1px solid #a78062;
            font-family: 'Segoe UI Semibold';
        }
        QPushButton#primary:hover { background: #aa876d; }
        QPushButton#petPrimary {
            background: #8f765f;
            color: #ffffff;
            border: 1px solid #7d6652;
            font-family: 'Segoe UI Semibold';
        }
        QPushButton#petPrimary:hover { background: #806954; }
        QPushButton#secondaryAction {
            background: #f6eee7;
            border: 1px solid #d3bba7;
            color: #6a5443;
            padding: 10px 14px;
        }

        QToolButton#tableAction, QToolButton#dangerAction {
            background: transparent;
            border: none;
            color: #7a604d;
            padding: 4px;
            min-width: 28px;
            min-height: 28px;
        }
        QToolButton#tableAction:hover { background: #f1e5da; border-radius: 8px; }
        QToolButton#dangerAction { color: #9a5151; }
        QToolButton#dangerAction:hover { background: #f8e9e6; border-radius: 8px; }
        QToolButton#drawerClose {
            background: transparent;
            color: #8b7462;
            border: none;
            font-size: 24px;
            min-width: 32px;
            min-height: 32px;
        }
        QToolButton#drawerClose:hover { color: #5c493b; background: #f1e4da; border-radius: 6px; }

        QLineEdit, QDateEdit, QTimeEdit, QSpinBox, QDoubleSpinBox, QTextEdit {
            background: #ffffff;
            color: #5b4b40;
            border: 1px solid #d8c7b9;
            border-radius: 10px;
            padding: 9px 11px;
            selection-background-color: #c9ad95;
        }
        QLineEdit:focus, QDateEdit:focus, QTimeEdit:focus, QSpinBox:focus,
        QDoubleSpinBox:focus, QTextEdit:focus { border: 1px solid #b28e71; }
        QLineEdit::placeholder, QTextEdit::placeholder { color: #b19d8d; }

        QTableWidget {
            background: #fffdf9;
            alternate-background-color: #fffdf9;
            border: 1px solid #dfd0c3;
            border-radius: 12px;
            gridline-color: #eadfd6;
            color: #604f43;
        }
        QTableWidget::item {
            border-bottom: 1px solid #eee4dc;
            padding: 10px 8px;
        }
        QTableWidget::item:selected { background: #ead9ca; color: #4f3e33; }
        QHeaderView::section {
            background: #f4e9df;
            color: #806957;
            border: none;
            border-bottom: 1px solid #dccbbb;
            padding: 11px 8px;
            font-size: 10px;
            font-family: 'Segoe UI Semibold';
        }

        QCalendarWidget QWidget { alternate-background-color: #f4e9df; }
        QCalendarWidget QAbstractItemView:enabled {
            color: #604f43;
            background: #fffdf9;
            selection-background-color: #b99577;
            selection-color: white;
        }
        QCalendarWidget QToolButton {
            color: #684f3f;
            background: transparent;
            border: none;
        }
        QCalendarWidget QSpinBox { background: white; color: #5b4b40; }

        QToolButton#stepDot {
            background: #efe4da;
            border: 1px solid #d8c4b3;
            border-radius: 19px;
            color: #8a725f;
            font-family: 'Segoe UI Semibold';
            font-size: 13px;
        }
        QToolButton#stepDot[active="true"] {
            background: #b99577;
            border: 1px solid #a77f61;
            color: white;
        }
        QPushButton#stepTab {
            background: transparent;
            border: none;
            color: #9a8170;
            padding: 1px 4px;
            font-size: 10px;
        }
        QPushButton#stepTab[active="true"] { color: #604b3c; }
        QFrame#stepLine, QFrame#drawerDivider { background: #e0d2c6; border: none; }
        QLabel#drawerHint { color: #a28a78; font-size: 9px; }
        QLabel#drawerTip {
            background: #f7efe8;
            color: #806c5d;
            border: 1px solid #ddcdbf;
            border-radius: 7px;
            padding: 10px;
        }

        QFrame#detailHero {
            background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                        stop:0 #ddc5b0, stop:1 #f0e3d7);
            border: 1px solid #c6a88f;
            border-radius: 14px;
        }
        QLabel#detailHeroAvatar {
            background: #a9876b;
            border: 1px solid #8f7059;
            border-radius: 20px;
            color: white;
            font-family: 'Segoe UI Semibold';
            font-size: 20px;
        }
        QLabel#detailHeroTitle { color: #4f3f34; font-family: 'Segoe UI Semibold'; font-size: 22px; }
        QLabel#detailHeroSub { color: #745f50; font-size: 11px; }
        QFrame#detailFieldCell, QFrame#detailInfoRow, QFrame#detailTabsBar {
            background: #fffdf9;
            border: 1px solid #dfd0c3;
            border-radius: 10px;
        }
        QLabel#detailGridLabel, QLabel#detailInfoLabel { color: #9a8270; font-size: 10px; }
        QLabel#detailGridValue, QLabel#detailInfoValue { color: #57463a; font-family: 'Segoe UI Semibold'; font-size: 13px; }
        QPushButton#detailTab {
            background: transparent;
            border: none;
            color: #9a8170;
            border-radius: 9px;
            padding: 8px 7px;
            font-size: 10px;
        }
        QPushButton#detailTab[active="true"] { background: #ead9ca; color: #5a4638; font-family: 'Segoe UI Semibold'; }

        QScrollArea { background: transparent; border: none; }
        QScrollBar:vertical {
            background: #f4ece5;
            width: 8px;
            margin: 0;
        }
        QScrollBar::handle:vertical {
            background: #cbb5a3;
            min-height: 30px;
            border-radius: 4px;
        }
        QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
        QScrollBar:horizontal { background: #f4ece5; height: 8px; }
        QScrollBar::handle:horizontal {
            background: #cbb5a3;
            min-width: 30px;
            border-radius: 4px;
        }
        QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }

        QMessageBox, QDialogButtonBox { background: #fbf8f4; }
    """)


def apply_style(app, company="machado"):
    if company == "caminhos":
        apply_style_caminhos(app)
    else:
        apply_style_machado(app)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setWindowIcon(load_app_icon())
    apply_style(app, "machado")
    w = MainWindow()
    # Dashboard abre maximizado para respeitar a área útil do monitor e nunca
    # ultrapassar a barra de tarefas. O usuário ainda pode restaurar a janela.
    if not getattr(w, "startup_cancelled", False):
        w.showMaximized()
    sys.exit(app.exec())
