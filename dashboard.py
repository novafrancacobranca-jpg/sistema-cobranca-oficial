# =========================
# BLOCO 1/4
# =========================
# dashboard.py
# ============================================================
# PAINEL INTELIGENTE DE COBRANÇA - VERSÃO ESTÁVEL + AGENDA + METAS + LGPD + EDIÇÃO PAGAMENTOS
# + META MENSALIDADES (EQUIVALENTE) + AUDITORIA (CORRIGIDA) + BACKFILL AGENDA ANTIGA
#
# - Streamlit + SQLite
# - Login (PBKDF2 SHA256 - lib padrão)
#
# PERFIS (role):
#   admin        -> permissão total + controla permissões/roles de todos
#   diretor      -> apenas métricas e visão enxuta
#   supervisora  -> visão completa + importações + metas + jurídico + edição/exclusão pagamentos + gestão usuários + auditoria
#   operador     -> carteira automática (saldo >= 400 e NÃO jurídico) + agenda própria
#   juridico     -> carteira geral + carteira jurídico + comissão + import jurídico + agenda + editar/excluir pagamentos do jurídico
#
# REGRAS:
# - Jurídico: +R$ 60 (taxa) na dívida, prazo 60 dias
# - Comissão: 6% apenas para Jéssica sobre recebidos do jurídico
# - Importação pagamentos: cria contrato placeholder se não existir (evita FOREIGN KEY)
#
# NOVO (ADMIN):
# - RBAC simples (role + permissões extras por usuário)
# - Admin é super-usuário: enxerga tudo e pode trocar roles/permissões
# - Coluna users.permissions (CSV) para exceções
#
# LGPD:
# - Não exibe nem grava nome e telefone (mesmo que venha na planilha)
#
# AUDITORIA:
# - Tabela audit_log com coluna "actor" (evita o erro "no such column: user")
# - Compatibilidade: se existir audit_log com esquema antigo, o app tenta se adaptar
#
# AGENDA (LEGADO):
# - Tarefas antigas que ficaram como "follow-up" agora ganham "título resolvido" via histórico (interactions)
# - Migração suave: tasks.notes (opcional)
# - Manutenção: backfill para “consertar” tarefas antigas no DB
#
# COMO RODAR:
#   pip install streamlit pandas openpyxl
#   python -m streamlit run dashboard.py
# ============================================================

import os
import io
import sqlite3
import hashlib
import secrets
import base64
import json
from typing import Optional, Dict, Any, List, Tuple

import pandas as pd
import streamlit as st
from datetime import datetime, date, time

# =========================
# CONFIG + THEME (FUTURISTA FUNDO BRANCO)
# =========================
st.set_page_config(
    page_title="Painel Inteligente de Cobrança",
    layout="wide",
    initial_sidebar_state="expanded",
)

def apply_futuristic_white_theme():
    """
    UI futurista (clean, fundo branco, cards, bordas suaves, micro-brilhos),
    sem depender de theme config externo.
    """
    st.markdown(
        """
        <style>
          :root{
            --bg:#ffffff;
            --text:#0b1220;
            --muted:#5b6475;
            --line:#e7ebf3;
            --card:#ffffff;
            --card2:#fbfcff;
            --shadow: 0 10px 30px rgba(16,24,40,.06);
            --shadow2: 0 6px 16px rgba(16,24,40,.06);
            --accent:#5b7cff;
            --accent2:#00c2ff;
            --ok:#12b76a;
            --warn:#f79009;
            --bad:#f04438;
            --radius: 18px;
          }

          /* App background */
          .stApp{
            background: var(--bg);
            color: var(--text);
          }

          /* Remove aquele “ar cinza” em alguns containers */
          [data-testid="stAppViewContainer"]{
            background: var(--bg);
          }

          /* Sidebar clean */
          [data-testid="stSidebar"]{
            background: linear-gradient(180deg, #ffffff 0%, #fbfcff 100%);
            border-right: 1px solid var(--line);
          }
          [data-testid="stSidebar"] *{
            color: var(--text);
          }

          /* Top padding */
          .block-container{
            padding-top: 1.1rem;
            padding-bottom: 2rem;
          }

          /* Titles */
          h1, h2, h3, h4{
            letter-spacing:-.02em;
          }
          h1{
            font-size: 1.85rem;
          }

          /* Card-ish look for expanders + elements */
          [data-testid="stExpander"]{
            border: 1px solid var(--line);
            border-radius: var(--radius);
            background: var(--card);
            box-shadow: var(--shadow2);
            overflow: hidden;
          }
          [data-testid="stExpander"] details summary{
            padding: .6rem 1rem;
          }

          /* Inputs */
          .stTextInput input, .stNumberInput input, .stDateInput input, .stTimeInput input, .stSelectbox div, .stMultiSelect div, .stTextArea textarea{
            border-radius: 14px !important;
            border: 1px solid var(--line) !important;
            background: #fff !important;
          }

          /* Buttons */
          .stButton button{
            border-radius: 14px !important;
            border: 1px solid var(--line) !important;
            background: linear-gradient(180deg, #ffffff 0%, #f7f9ff 100%) !important;
            box-shadow: 0 10px 26px rgba(16,24,40,.08) !important;
            transition: transform .06s ease, box-shadow .2s ease, border-color .2s ease !important;
            font-weight: 650 !important;
          }
          .stButton button:hover{
            transform: translateY(-1px);
            border-color: rgba(91,124,255,.35) !important;
            box-shadow: 0 14px 34px rgba(16,24,40,.10) !important;
          }
          .stButton button:active{
            transform: translateY(0px);
            box-shadow: 0 10px 26px rgba(16,24,40,.08) !important;
          }

          /* Metrics */
          [data-testid="stMetric"]{
            border: 1px solid var(--line);
            border-radius: var(--radius);
            background: linear-gradient(180deg, #ffffff 0%, #fbfcff 100%);
            box-shadow: var(--shadow);
            padding: 14px 14px 10px 14px;
          }
          [data-testid="stMetricLabel"]{
            color: var(--muted) !important;
            font-weight: 650;
          }
          [data-testid="stMetricValue"]{
            letter-spacing:-.02em;
          }

          /* Dataframes */
          [data-testid="stDataFrame"]{
            border-radius: var(--radius);
            border: 1px solid var(--line);
            overflow: hidden;
            box-shadow: var(--shadow2);
          }

          /* Tabs */
          button[data-baseweb="tab"]{
            border-radius: 12px;
            padding: 10px 14px;
          }
          div[data-baseweb="tab-list"]{
            gap: .35rem;
          }

          /* Divider */
          hr{
            border-color: var(--line) !important;
          }

          /* Make warnings/infos look nicer */
          .stAlert{
            border-radius: var(--radius) !important;
            border: 1px solid var(--line) !important;
            box-shadow: var(--shadow2) !important;
          }

          /* Subtle neon line for headers */
          .neonbar{
            height: 4px;
            border-radius: 999px;
            background: linear-gradient(90deg, rgba(91,124,255,.9), rgba(0,194,255,.9));
            box-shadow: 0 8px 26px rgba(0,194,255,.18);
            margin: .35rem 0 1rem 0;
          }

          /* Hide Streamlit footer/menu */
          #MainMenu {visibility: hidden;}
          footer {visibility: hidden;}
        </style>
        """,
        unsafe_allow_html=True,
    )

apply_futuristic_white_theme()

st.markdown("## Painel Inteligente de Cobrança")
st.markdown('<div class="neonbar"></div>', unsafe_allow_html=True)

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.getenv("DB_PATH", os.path.join(APP_DIR, "cobranca.db"))

JURIDICO_TAXA = 60.0
JURIDICO_PRAZO_DIAS = 60
COMISSAO_JESSICA = 0.06

# Notificações de agenda
REMINDER_SOON_MINUTES = 60   # "próximo" se faltar <= 60 min
REMINDER_PAST_SHOW = True    # mostrar atrasados

# Títulos “genéricos” antigos (pra resolver com histórico)
GENERIC_TASK_TOKENS = [
    "follow-up",
    "retornar contato",
    "retornar contato / follow-up",
    "retornar contato / follow up",
    "retorno",
    "retornar",
]

# =========================
# TIME HELPERS
# =========================
def now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")

def today_iso() -> str:
    return date.today().isoformat()

def month_key(d: Optional[date] = None) -> str:
    dd = d or date.today()
    return f"{dd.year:04d}-{dd.month:02d}"

def local_naive_now() -> datetime:
    """
    Garante datetime local *naive* (sem tzinfo).
    Evita erro: can't subtract offset-naive and offset-aware datetimes
    """
    try:
        return datetime.now().astimezone().replace(tzinfo=None)
    except Exception:
        return datetime.now()

def to_local_naive(dt: Optional[datetime]) -> Optional[datetime]:
    if dt is None:
        return None
    try:
        if dt.tzinfo is not None:
            return dt.astimezone().replace(tzinfo=None)
        return dt
    except Exception:
        try:
            return dt.replace(tzinfo=None)
        except Exception:
            return dt

def parse_dt(s: Optional[str]) -> Optional[datetime]:
    """
    Lê string ISO (com ou sem timezone) e devolve datetime *naive local*.
    """
    if not s:
        return None

    # 1) tenta ISO direto
    try:
        dt = datetime.fromisoformat(str(s))
        return to_local_naive(dt)
    except Exception:
        pass

    # 2) tenta pandas (muito flexível)
    try:
        ts = pd.to_datetime(s, errors="coerce", utc=True)
        if pd.isna(ts):
            return None
        try:
            dt = ts.tz_convert(None).to_pydatetime()
        except Exception:
            dt = ts.to_pydatetime()
        return to_local_naive(dt)
    except Exception:
        return None

def fmt_money(v: float) -> str:
    try:
        valor = f"{float(v):,.2f}"
        valor = valor.replace(",", "X").replace(".", ",").replace("X", ".")
        return f"R$ {valor}"
    except Exception:
        return "R$ 0,00"

def clip_text(s: Optional[str], n: int = 80) -> str:
    s = (s or "").strip().replace("\n", " ")
    if not s:
        return ""
    return (s[: n - 3] + "...") if len(s) > n else s

# =========================
# PASSWORD (PBKDF2)
# =========================
def hash_pw(plain: str) -> str:
    iterations = 200_000
    salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", plain.encode("utf-8"), salt, iterations)
    return "pbkdf2_sha256${}${}${}".format(
        iterations,
        base64.b64encode(salt).decode("utf-8"),
        base64.b64encode(dk).decode("utf-8"),
    )

def verify_pw(plain: str, stored: str) -> bool:
    try:
        if not stored or not stored.startswith("pbkdf2_sha256$"):
            return False
        _, it_s, salt_b64, hash_b64 = stored.split("$", 3)
        iterations = int(it_s)
        salt = base64.b64decode(salt_b64.encode("utf-8"))
        expected = base64.b64decode(hash_b64.encode("utf-8"))
        dk = hashlib.pbkdf2_hmac("sha256", plain.encode("utf-8"), salt, iterations)
        return secrets.compare_digest(dk, expected)
    except Exception:
        return False

# =========================
# DB
# =========================
def get_conn():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA foreign_keys=ON;")
    return conn

def fetch_one(query, params=()):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(query, params)
    row = cur.fetchone()
    conn.close()
    return row

def fetch_all(query, params=()):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(query, params)
    rows = cur.fetchall()
    conn.close()
    return rows

def execute(query, params=()):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(query, params)
    conn.commit()
    conn.close()

def table_columns(table: str) -> List[str]:
    conn = get_conn()
    cur = conn.cursor()
    try:
        cur.execute(f"PRAGMA table_info({table})")
        cols = [r[1] for r in cur.fetchall()]
    finally:
        conn.close()
    return cols

def ensure_column(table: str, col_name: str, col_def_sql: str):
    """
    Migração leve: se coluna não existir, adiciona.
    col_def_sql = "colname TYPE DEFAULT ..."
    """
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(f"PRAGMA table_info({table})")
    cols = [r[1] for r in cur.fetchall()]
    if col_name not in cols:
        cur.execute(f"ALTER TABLE {table} ADD COLUMN {col_def_sql}")
        conn.commit()
    conn.close()

def ensure_table_audit_log():
    conn = get_conn()
    cur = conn.cursor()
    # Tabela “canônica” (nova):
    cur.execute("""
        CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL,
            actor TEXT NOT NULL,
            action TEXT NOT NULL,
            entity TEXT,
            entity_id TEXT,
            details TEXT
        );
    """)
    conn.commit()
    conn.close()

def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        display_name TEXT NOT NULL,
        role TEXT NOT NULL, -- admin | diretor | supervisora | operador | juridico
        password_hash TEXT NOT NULL,
        must_change_pw INTEGER NOT NULL DEFAULT 1,
        permissions TEXT, -- CSV permissões extras (ex: "import_data,manage_users")
        created_at TEXT NOT NULL
    );
    """)

    # OBS: Mantemos phone/email por compatibilidade, mas LGPD do app não grava/exibe telefone nem nome.
    cur.execute("""
    CREATE TABLE IF NOT EXISTS contracts (
        contract_id TEXT PRIMARY KEY,
        client_name TEXT,
        phone TEXT,
        email TEXT,

        base_total REAL NOT NULL DEFAULT 0,
        qtd_mensalidades INTEGER NOT NULL DEFAULT 0,
        legal_fee REAL NOT NULL DEFAULT 0,
        total_effective REAL NOT NULL DEFAULT 0,
        total_paid REAL NOT NULL DEFAULT 0,
        saldo REAL NOT NULL DEFAULT 0,

        status TEXT NOT NULL DEFAULT 'EM_ABERTO',
        assigned_to TEXT,
        is_legal INTEGER NOT NULL DEFAULT 0,
        legal_sent_date TEXT,

        last_contact_date TEXT,
        next_action_date TEXT,

        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
    );
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS payments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_id TEXT NOT NULL,
        payment_date TEXT NOT NULL, -- YYYY-MM-DD
        amount REAL NOT NULL,
        payment_type TEXT,
        imported_at TEXT NOT NULL,
        raw_ref TEXT,
        FOREIGN KEY(contract_id) REFERENCES contracts(contract_id) ON DELETE CASCADE
    );
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS promises (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_id TEXT NOT NULL,
        promise_date TEXT NOT NULL, -- YYYY-MM-DD (legado)
        promise_datetime TEXT,      -- ISO datetime (novo)
        amount REAL NOT NULL,
        pay_channel TEXT,           -- PIX | Cartão | Boleto | Dinheiro | Outro
        needs_pix_link INTEGER NOT NULL DEFAULT 0, -- 1 se PIX e precisa gerar link
        reminder_minutes INTEGER NOT NULL DEFAULT 60,
        created_by TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'EM_ABERTO',
        fulfilled_date TEXT,
        created_at TEXT NOT NULL,
        FOREIGN KEY(contract_id) REFERENCES contracts(contract_id) ON DELETE CASCADE
    );
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS interactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_id TEXT NOT NULL,
        contact_date TEXT NOT NULL,
        channel TEXT NOT NULL,
        outcome TEXT NOT NULL,
        notes TEXT,
        created_by TEXT NOT NULL,
        next_action_date TEXT,
        created_at TEXT NOT NULL,
        FOREIGN KEY(contract_id) REFERENCES contracts(contract_id) ON DELETE CASCADE
    );
    """)

    # Agenda / tarefas
    cur.execute("""
    CREATE TABLE IF NOT EXISTS tasks (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        assigned_to TEXT NOT NULL,      -- username
        due_datetime TEXT NOT NULL,     -- ISO datetime
        title TEXT NOT NULL,
        contract_id TEXT,
        status TEXT NOT NULL DEFAULT 'PENDENTE', -- PENDENTE | FEITO | CANCELADO
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL
    );
    """)

    # Metas
    cur.execute("""
    CREATE TABLE IF NOT EXISTS goals (
        month TEXT PRIMARY KEY,         -- YYYY-MM
        meta_mensalidades INTEGER NOT NULL DEFAULT 0,
        meta_valor REAL NOT NULL DEFAULT 0,
        updated_by TEXT,
        updated_at TEXT
    );
    """)

    conn.commit()
    conn.close()

    # Migrações suaves
    ensure_column("promises", "promise_datetime", "promise_datetime TEXT")
    ensure_column("promises", "pay_channel", "pay_channel TEXT")
    ensure_column("promises", "needs_pix_link", "needs_pix_link INTEGER NOT NULL DEFAULT 0")
    ensure_column("promises", "reminder_minutes", "reminder_minutes INTEGER NOT NULL DEFAULT 60")
    ensure_column("contracts", "qtd_mensalidades", "qtd_mensalidades INTEGER NOT NULL DEFAULT 0")
    ensure_column("users", "permissions", "permissions TEXT")

    # NOVO: notes em tasks (pra backfill e pra tarefas futuras, sem quebrar legado)
    ensure_column("tasks", "notes", "notes TEXT")
    ensure_column("tasks", "source_interaction_id", "source_interaction_id INTEGER")

    # Auditoria corrigida
    ensure_table_audit_log()
    # Se existir audit_log antigo sem actor, cria actor (compatibilidade)
    try:
        ensure_column("audit_log", "actor", "actor TEXT")
        ensure_column("audit_log", "entity", "entity TEXT")
        ensure_column("audit_log", "entity_id", "entity_id TEXT")
        ensure_column("audit_log", "details", "details TEXT")
        ensure_column("audit_log", "action", "action TEXT")
        ensure_column("audit_log", "created_at", "created_at TEXT")
    except Exception:
        pass

# =========================
# DEFAULT USERS
# =========================
def ensure_default_users():
    defaults = [
        ("admin",   "Administrador",          "admin"),
        ("rafael",  "Rafael (Diretor)",       "diretor"),
        ("fabiana", "Fabiana (Supervisora)",  "supervisora"),
        ("elisa",   "Elisa (Operadora)",      "operador"),
        ("jessica", "Jéssica (Jurídico)",     "juridico"),
    ]
    conn = get_conn()
    cur = conn.cursor()
    for username, display_name, role in defaults:
        cur.execute("SELECT 1 FROM users WHERE username = ?", (username,))
        if not cur.fetchone():
            cur.execute("""
                INSERT INTO users (username, display_name, role, password_hash, must_change_pw, permissions, created_at)
                VALUES (?, ?, ?, ?, 1, ?, ?)
            """, (username, display_name, role, hash_pw("1234"), None, now_iso()))
    conn.commit()
    conn.close()

# =========================
# AUDIT LOG (CORRIGIDO + COMPAT)
# =========================
def audit_log(action: str, actor: str, entity: Optional[str] = None, entity_id: Optional[str] = None, details: Optional[Dict[str, Any]] = None):
    """
    Grava auditoria sem depender de coluna 'user' (que gerou seu erro).
    """
    try:
        payload = json.dumps(details or {}, ensure_ascii=False)
    except Exception:
        payload = "{}"
    try:
        execute("""
            INSERT INTO audit_log (created_at, actor, action, entity, entity_id, details)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (now_iso(), actor, action, entity, str(entity_id) if entity_id is not None else None, payload))
    except Exception:
        # Se a tabela estiver num estado legado muito estranho, não derruba o app
        pass

def audit_select_query(where_sql: str = "") -> Tuple[str, List[str]]:
    """
    Monta SELECT compatível com schemas antigos.
    Se existir coluna "user" antiga, usa ela como fallback.
    Retorna (query, cols)
    """
    cols = table_columns("audit_log")
    # escolher nomes possíveis
    col_actor = "actor" if "actor" in cols else ("user" if "user" in cols else None)
    col_created = "created_at" if "created_at" in cols else ("created" if "created" in cols else None)
    col_action = "action" if "action" in cols else ("event" if "event" in cols else None)
    col_entity = "entity" if "entity" in cols else None
    col_entity_id = "entity_id" if "entity_id" in cols else ("entityid" if "entityid" in cols else None)
    col_details = "details" if "details" in cols else ("data" if "data" in cols else None)

    select_parts = []
    out_cols = []

    # id quase sempre existe
    select_parts.append("id")
    out_cols.append("id")

    if col_created:
        select_parts.append(f"{col_created} as created_at")
        out_cols.append("created_at")
    else:
        select_parts.append("NULL as created_at")
        out_cols.append("created_at")

    if col_actor:
        select_parts.append(f"{col_actor} as actor")
        out_cols.append("actor")
    else:
        select_parts.append("NULL as actor")
        out_cols.append("actor")

    if col_action:
        select_parts.append(f"{col_action} as action")
        out_cols.append("action")
    else:
        select_parts.append("NULL as action")
        out_cols.append("action")

    if col_entity:
        select_parts.append(f"{col_entity} as entity")
        out_cols.append("entity")
    else:
        select_parts.append("NULL as entity")
        out_cols.append("entity")

    if col_entity_id:
        select_parts.append(f"{col_entity_id} as entity_id")
        out_cols.append("entity_id")
    else:
        select_parts.append("NULL as entity_id")
        out_cols.append("entity_id")

    if col_details:
        select_parts.append(f"{col_details} as details")
        out_cols.append("details")
    else:
        select_parts.append("NULL as details")
        out_cols.append("details")

    q = f"SELECT {', '.join(select_parts)} FROM audit_log {where_sql}"
    return q, out_cols

def df_audit(where_sql: str = "", params=()):
    q, cols = audit_select_query(where_sql)
    rows = fetch_all(q, params)
    return pd.DataFrame(rows, columns=cols)

# =========================
# RBAC (ROLE + PERMISSÕES)
# =========================
ALL_PERMS = [
    "view_dashboard",
    "import_data",
    "manage_portfolio",
    "manage_legal",
    "manage_payments",
    "manage_goals",
    "manage_users",
    "view_commission",
    "manage_tasks",
    "view_audit",
]

def parse_perms(perm_str: Optional[str]) -> set:
    if not perm_str:
        return set()
    return {p.strip() for p in str(perm_str).split(",") if p.strip()}

def get_user_permissions(username: str) -> set:
    row = fetch_one("SELECT permissions FROM users WHERE username = ?", (username,))
    if not row:
        return set()
    return parse_perms(row[0])

def has_perm(role: str, username: str, perm: str) -> bool:
    if role == "admin":
        return True

    if role == "diretor":
        base = {"view_dashboard"}

    elif role == "supervisora":
        base = {
            "view_dashboard", "import_data", "manage_portfolio", "manage_legal",
            "manage_payments", "manage_goals", "manage_users", "manage_tasks", "view_audit"
        }

    elif role == "juridico":
        base = {"view_dashboard", "manage_portfolio", "manage_payments", "manage_tasks", "view_commission", "view_audit"}

    elif role == "operador":
        base = {"view_dashboard", "manage_portfolio", "manage_tasks"}

    else:
        base = set()

    if perm in base:
        return True

    extra = get_user_permissions(username)
    return perm in extra
# =========================
# BLOCO 2/4
# =========================
# =========================
# BUSINESS RULES
# =========================
def calc_risco(saldo: float) -> str:
    if saldo >= 600:
        return "E - Crítico"
    if saldo >= 400:
        return "D - Alto"
    if saldo >= 200:
        return "C - Médio"
    if saldo > 0:
        return "B - Baixo"
    return "A - Ok"

def compute_scores(saldo: float, total_paid: float, promessa_quebrada: int) -> dict:
    score_pag = 50
    if saldo >= 400:
        score_pag -= 25
    elif saldo >= 300:
        score_pag -= 15
    elif saldo >= 200:
        score_pag -= 5
    if total_paid > 0:
        score_pag += 20
    score_pag = max(min(score_pag, 100), 0)

    score_prej = 95 if saldo >= 400 else 70 if saldo >= 300 else 40 if saldo > 0 else 0
    prob = max(min(score_pag * 0.7, 100), 0)

    prioridade = (
        saldo * 0.45 +
        score_prej * 0.25 -
        score_pag * 0.15 +
        (100 - prob) * 0.15 +
        promessa_quebrada * 120
    )

    return {
        "score_pagamento": score_pag,
        "score_prejuridico": score_prej,
        "prob_pagamento_%": prob,
        "prioridade": prioridade
    }

def assign_contracts_automatically():
    """
    - Jurídico (is_legal=1) -> jessica
    - Não jurídico:
        saldo >= 400 -> elisa
        saldo < 400  -> jessica
    Só atribui se assigned_to estiver vazio/nulo.
    """
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        SELECT contract_id, saldo, is_legal, assigned_to
        FROM contracts
        WHERE status NOT IN ('QUITADO','CANCELADO')
    """)
    rows = cur.fetchall()

    upd = []
    for cid, saldo, is_legal, assigned_to in rows:
        if assigned_to and str(assigned_to).strip():
            continue
        if int(is_legal) == 1:
            upd.append(("jessica", now_iso(), cid))
        else:
            if float(saldo) >= 400:
                upd.append(("elisa", now_iso(), cid))
            else:
                upd.append(("jessica", now_iso(), cid))

    if upd:
        cur.executemany("""
            UPDATE contracts SET assigned_to = ?, updated_at = ?
            WHERE contract_id = ?
        """, upd)

    conn.commit()
    conn.close()

def recompute_aggregates_for_contracts(contract_ids=None):
    """
    Recalcula: total_paid, total_effective, saldo e status.
    Baixa automática promessas:
      - EM_ABERTO -> CUMPRIDA se soma pagamentos >= promessa (desde a data)
      - EM_ABERTO -> QUEBRADA se data passou e não cumpriu
    """
    conn = get_conn()
    cur = conn.cursor()

    if contract_ids is None:
        cur.execute("SELECT contract_id, base_total, legal_fee FROM contracts")
        contracts = cur.fetchall()
    else:
        if not contract_ids:
            conn.close()
            return
        marks = ",".join(["?"] * len(contract_ids))
        cur.execute(
            f"SELECT contract_id, base_total, legal_fee FROM contracts WHERE contract_id IN ({marks})",
            tuple(contract_ids)
        )
        contracts = cur.fetchall()

    for cid, base_total, legal_fee in contracts:
        cur.execute("SELECT COALESCE(SUM(amount),0) FROM payments WHERE contract_id = ?", (cid,))
        total_paid = float(cur.fetchone()[0] or 0)

        total_effective = float(base_total or 0) + float(legal_fee or 0)
        saldo = max(total_effective - total_paid, 0)

        cur.execute("SELECT status FROM contracts WHERE contract_id = ?", (cid,))
        status = (cur.fetchone() or ["EM_ABERTO"])[0]
        new_status = status

        if saldo <= 0 and status not in ("CANCELADO",):
            new_status = "QUITADO"
        elif saldo > 0 and status == "QUITADO":
            new_status = "EM_ABERTO"

        cur.execute("""
            UPDATE contracts
               SET total_paid = ?, total_effective = ?, saldo = ?, status = ?, updated_at = ?
             WHERE contract_id = ?
        """, (total_paid, total_effective, saldo, new_status, now_iso(), cid))

        # promessas (usar promise_datetime se tiver; senão promise_date)
        cur.execute("""
            SELECT id, COALESCE(promise_datetime, promise_date) as pdt, amount
              FROM promises
             WHERE contract_id = ? AND status = 'EM_ABERTO'
        """, (cid,))
        prom_rows = cur.fetchall()

        for pid, pdt_str, pamount in prom_rows:
            base_date = None
            try:
                dt = pd.to_datetime(pdt_str, errors="coerce")
                if pd.isna(dt):
                    base_date = None
                else:
                    base_date = dt.date()
            except Exception:
                base_date = None
            if not base_date:
                base_date = date.today()

            cur.execute("""
                SELECT COALESCE(SUM(amount),0)
                  FROM payments
                 WHERE contract_id = ?
                   AND date(payment_date) >= date(?)
            """, (cid, base_date.isoformat()))
            paid_since = float(cur.fetchone()[0] or 0)

            if paid_since >= float(pamount):
                cur.execute("""
                    UPDATE promises
                       SET status = 'CUMPRIDA', fulfilled_date = ?
                     WHERE id = ?
                """, (today_iso(), pid))
            else:
                if base_date < date.today():
                    cur.execute("UPDATE promises SET status = 'QUEBRADA' WHERE id = ?", (pid,))

    conn.commit()
    conn.close()
    assign_contracts_automatically()

# =========================
# AGENDA / TASKS
# =========================
def create_task(assigned_to: str, due_dt: datetime, title: str, created_by: str, contract_id: Optional[str] = None, notes: Optional[str] = None, source_interaction_id: Optional[int] = None):
    execute("""
        INSERT INTO tasks (assigned_to, due_datetime, title, contract_id, status, created_by, created_at, notes, source_interaction_id)
        VALUES (?, ?, ?, ?, 'PENDENTE', ?, ?, ?, ?)
    """, (
        assigned_to,
        to_local_naive(due_dt).isoformat(timespec="seconds"),
        title,
        contract_id,
        created_by,
        now_iso(),
        (notes or None),
        int(source_interaction_id) if source_interaction_id else None
    ))

def tasks_for_user(username: str, role: str):
    if role in ("supervisora", "admin"):
        rows = fetch_all("""
            SELECT id, assigned_to, due_datetime, title, contract_id, status, COALESCE(notes,''), source_interaction_id
              FROM tasks
             WHERE status = 'PENDENTE'
             ORDER BY datetime(due_datetime) ASC
        """)
    else:
        rows = fetch_all("""
            SELECT id, assigned_to, due_datetime, title, contract_id, status, COALESCE(notes,''), source_interaction_id
              FROM tasks
             WHERE status = 'PENDENTE' AND assigned_to = ?
             ORDER BY datetime(due_datetime) ASC
        """, (username,))
    return pd.DataFrame(rows, columns=["id", "assigned_to", "due_datetime", "title", "contract_id", "status", "notes", "source_interaction_id"])

def mark_task(task_id: int, status: str):
    execute("UPDATE tasks SET status = ? WHERE id = ?", (status, int(task_id)))

def is_generic_task_title(title: str) -> bool:
    t = (title or "").strip().lower()
    if not t:
        return True
    return any(tok in t for tok in GENERIC_TASK_TOKENS)

def best_interaction_snippet_for_contract(contract_id: str, around_dt: Optional[datetime] = None) -> Tuple[Optional[int], str]:
    """
    Tenta achar a melhor anotação de interactions pra usar como “resolução” de tarefa antiga.
    Estratégia:
    - pega última interação do contrato (ou a mais próxima da data da tarefa se fornecida)
    - monta “Follow-up (Canal / Resultado) — notas”
    """
    if not contract_id:
        return None, ""

    if around_dt is None:
        row = fetch_one("""
            SELECT id, channel, outcome, notes, contact_date
              FROM interactions
             WHERE contract_id = ?
             ORDER BY datetime(contact_date) DESC
             LIMIT 1
        """, (contract_id,))
    else:
        d = around_dt.date().isoformat()
        row = fetch_one("""
            SELECT id, channel, outcome, notes, contact_date
              FROM interactions
             WHERE contract_id = ?
               AND date(contact_date) = date(?)
             ORDER BY datetime(contact_date) DESC
             LIMIT 1
        """, (contract_id, d))
        if not row:
            row = fetch_one("""
                SELECT id, channel, outcome, notes, contact_date
                  FROM interactions
                 WHERE contract_id = ?
                 ORDER BY datetime(contact_date) DESC
                 LIMIT 1
            """, (contract_id,))

    if not row:
        return None, ""

    iid, channel, outcome, notes, _ = row
    base = f"Follow-up ({channel} / {outcome})"
    nt = clip_text(notes, 80)
    if nt:
        base += f" — {nt}"
    return int(iid), base

def resolve_task_title(row: Dict[str, Any]) -> str:
    """
    Se for tarefa antiga e genérica, tenta “resolver” o título via interactions.
    Não muda DB automaticamente. Apenas melhora visual.
    """
    title = row.get("title") or ""
    contract_id = row.get("contract_id") or ""
    notes = (row.get("notes") or "").strip()

    if notes and is_generic_task_title(title):
        return notes

    if is_generic_task_title(title) and contract_id:
        due_dt = parse_dt(row.get("due_datetime"))
        _, snippet = best_interaction_snippet_for_contract(contract_id, around_dt=due_dt)
        if snippet:
            return snippet

    return title

def backfill_legacy_tasks(max_rows: int = 5000) -> int:
    """
    Atualiza tasks antigas genéricas:
    - preenche tasks.notes (e opcionalmente o title) com snippet do histórico
    """
    rows = fetch_all("""
        SELECT id, title, contract_id, due_datetime, COALESCE(notes,'')
          FROM tasks
         WHERE status = 'PENDENTE'
         ORDER BY id ASC
         LIMIT ?
    """, (int(max_rows),))

    updated = 0
    for tid, title, cid, due_dt, notes in rows:
        if not cid:
            continue
        if notes and notes.strip():
            continue
        if not is_generic_task_title(title or ""):
            continue

        dt = parse_dt(due_dt)
        iid, snippet = best_interaction_snippet_for_contract(str(cid), around_dt=dt)
        if not snippet:
            continue

        execute("""
            UPDATE tasks
               SET notes = ?, source_interaction_id = ?
             WHERE id = ?
        """, (snippet, int(iid) if iid else None, int(tid)))
        updated += 1

    return updated

def show_notifications(username: str, role: str):
    df = tasks_for_user(username, role)
    if df.empty:
        return

    now = local_naive_now()

    df["due_dt"] = df["due_datetime"].apply(parse_dt)
    df = df[df["due_dt"].notna()].copy()
    if df.empty:
        return

    df["due_dt"] = df["due_dt"].apply(to_local_naive)
    df["mins_to"] = df["due_dt"].apply(lambda d: int((d - now).total_seconds() // 60))

    overdue = df[df["mins_to"] < 0].sort_values("mins_to")
    soon = df[(df["mins_to"] >= 0) & (df["mins_to"] <= REMINDER_SOON_MINUTES)].sort_values("mins_to")

    msgs = []
    if REMINDER_PAST_SHOW and not overdue.empty:
        top = overdue.head(3)
        msgs.append(f"⏰ **{len(overdue)} tarefa(s) atrasada(s)** (mostrando 3):")
        for _, r in top.iterrows():
            cid = r["contract_id"] or "-"
            title = resolve_task_title(r.to_dict())
            msgs.append(f"- {title} | Contrato: {cid} | atraso: {abs(int(r['mins_to']))} min")

    if not soon.empty:
        top = soon.head(3)
        msgs.append(f"🔔 **{len(soon)} tarefa(s) nas próximas {REMINDER_SOON_MINUTES} min** (mostrando 3):")
        for _, r in top.iterrows():
            cid = r["contract_id"] or "-"
            title = resolve_task_title(r.to_dict())
            msgs.append(f"- {title} | Contrato: {cid} | em: {int(r['mins_to'])} min")

    if msgs:
        st.sidebar.warning("\n".join(msgs))
        try:
            st.toast("Você tem compromissos pendentes na agenda.", icon="⏰")
        except Exception:
            pass

# =========================
# METAS
# =========================
def get_goal(mkey: str):
    row = fetch_one("SELECT month, meta_mensalidades, meta_valor FROM goals WHERE month = ?", (mkey,))
    if not row:
        return {"month": mkey, "meta_mensalidades": 0, "meta_valor": 0.0}
    return {"month": row[0], "meta_mensalidades": int(row[1] or 0), "meta_valor": float(row[2] or 0)}

def upsert_goal(mkey: str, meta_mensalidades: int, meta_valor: float, user: str):
    execute("""
        INSERT INTO goals (month, meta_mensalidades, meta_valor, updated_by, updated_at)
        VALUES (?, ?, ?, ?, ?)
        ON CONFLICT(month) DO UPDATE SET
            meta_mensalidades=excluded.meta_mensalidades,
            meta_valor=excluded.meta_valor,
            updated_by=excluded.updated_by,
            updated_at=excluded.updated_at
    """, (mkey, int(meta_mensalidades), float(meta_valor), user, now_iso()))

# =========================
# IMPORT / VALIDATION (LGPD: ignora nome e telefone)
# =========================
def read_uploaded_file(file) -> pd.DataFrame:
    name = file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(file)
    return pd.read_excel(file)

def normalize_cols(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = out.columns.astype(str).str.strip().str.lower()
    return out

def clean_contract_id(series: pd.Series) -> pd.Series:
    return (
        series.astype(str)
        .str.replace("\u00a0", "", regex=False)
        .str.strip()
    )

def validate_debtors_df(df: pd.DataFrame) -> pd.DataFrame:
    df = normalize_cols(df)

    mapa = {
        "contrato": "contract_id",
        "n contrato": "contract_id",
        "nº contrato": "contract_id",
        "numero contrato": "contract_id",
        "número contrato": "contract_id",
        "numero_contrato": "contract_id",
        "cliente": "contract_id",
        "código": "contract_id",
        "codigo": "contract_id",
        "id": "contract_id",

        "email": "email",
        "e-mail": "email",

        "total": "base_total",
        "valor total": "base_total",
        "valor_total": "base_total",
        "valor": "base_total",
        "divida": "base_total",
        "dívida": "base_total",
        "valor_devido": "base_total",
        "saldo": "base_total",

        "mensalidades": "qtd_mensalidades",
        "qtd_mensalidades": "qtd_mensalidades",
        "qtde_mensalidades": "qtd_mensalidades",
        "parcelas": "qtd_mensalidades",
        "qtd_parcelas": "qtd_mensalidades",
    }
    df = df.rename(columns=mapa)

    if "contract_id" not in df.columns:
        st.error("❌ Base de devedores: não encontrei a coluna do contrato (ex: 'contrato').")
        st.stop()

    if "base_total" not in df.columns:
        st.error("❌ Base de devedores: não encontrei a coluna do valor (ex: 'total').")
        st.stop()

    df["contract_id"] = clean_contract_id(df["contract_id"])
    df["base_total"] = pd.to_numeric(df["base_total"], errors="coerce").fillna(0)

    if "qtd_mensalidades" not in df.columns:
        df["qtd_mensalidades"] = 0
    df["qtd_mensalidades"] = pd.to_numeric(df["qtd_mensalidades"], errors="coerce").fillna(0).astype(int)
    df.loc[df["qtd_mensalidades"] < 0, "qtd_mensalidades"] = 0

    # LGPD: não armazenar nome nem telefone
    df["client_name"] = None
    df["phone"] = None

    if "email" not in df.columns:
        df["email"] = None

    df = df[df["contract_id"].str.len() > 0].copy()
    return df[["contract_id", "client_name", "phone", "email", "base_total", "qtd_mensalidades"]]

def validate_payments_df(df: pd.DataFrame) -> pd.DataFrame:
    df = normalize_cols(df)

    mapa = {
        "contrato": "contract_id",
        "n contrato": "contract_id",
        "nº contrato": "contract_id",
        "numero contrato": "contract_id",
        "número contrato": "contract_id",
        "numero_contrato": "contract_id",

        "valor pago": "amount",
        "valor_pago": "amount",
        "pago": "amount",
        "valor": "amount",
        "recebido": "amount",

        "data": "payment_date",
        "data_pagamento": "payment_date",
        "pagamento": "payment_date",
        "dt_pag": "payment_date",

        "tipo": "payment_type",
        "modalidade": "payment_type",
        "forma": "payment_type",
        "forma_pagamento": "payment_type",
        "forma pagamento": "payment_type",
        "meio": "payment_type",

        "referencia": "raw_ref",
        "ref": "raw_ref",
        "id_transacao": "raw_ref",
        "transacao": "raw_ref",
        "documento": "raw_ref",
    }
    df = df.rename(columns=mapa)

    if "contract_id" not in df.columns:
        st.error("❌ Pagamentos: não encontrei a coluna do contrato (ex: 'contrato').")
        st.stop()

    if "amount" not in df.columns:
        st.error("❌ Pagamentos: não encontrei a coluna do valor pago (ex: 'valor pago').")
        st.stop()

    if "payment_date" not in df.columns:
        df["payment_date"] = today_iso()

    df["contract_id"] = clean_contract_id(df["contract_id"])
    df["amount"] = pd.to_numeric(df["amount"], errors="coerce").fillna(0)

    df["payment_date"] = pd.to_datetime(df["payment_date"], errors="coerce").dt.date
    df["payment_date"] = df["payment_date"].fillna(date.today())
    df["payment_date"] = df["payment_date"].astype(str)

    if "payment_type" not in df.columns:
        df["payment_type"] = None
    if "raw_ref" not in df.columns:
        df["raw_ref"] = None

    df = df[(df["contract_id"].str.len() > 0) & (df["amount"] > 0)].copy()
    return df[["contract_id", "payment_date", "amount", "payment_type", "raw_ref"]]

def validate_legal_df(df: pd.DataFrame) -> pd.DataFrame:
    df = normalize_cols(df)

    mapa = {
        "contrato": "contract_id",
        "n contrato": "contract_id",
        "nº contrato": "contract_id",
        "numero contrato": "contract_id",
        "número contrato": "contract_id",
        "numero_contrato": "contract_id",
        "cliente": "contract_id",

        "email": "email",
        "e-mail": "email",

        "total": "base_total",
        "saldo": "base_total",
        "valor": "base_total",
        "valor_total": "base_total",
        "divida": "base_total",
        "dívida": "base_total",
        "valor_devido": "base_total",

        "data_envio": "legal_sent_date",
        "data envio": "legal_sent_date",
        "enviado": "legal_sent_date",
        "entrada": "legal_sent_date",
        "data": "legal_sent_date",
    }
    df = df.rename(columns=mapa)

    if "contract_id" not in df.columns:
        st.error("❌ Jurídico: não encontrei a coluna do contrato (ex: 'contrato').")
        st.stop()

    df["contract_id"] = clean_contract_id(df["contract_id"])

    if "base_total" not in df.columns:
        df["base_total"] = 0.0
    df["base_total"] = pd.to_numeric(df["base_total"], errors="coerce").fillna(0)

    if "legal_sent_date" not in df.columns:
        df["legal_sent_date"] = today_iso()
    else:
        dtx = pd.to_datetime(df["legal_sent_date"], errors="coerce")
        df["legal_sent_date"] = dtx.dt.date
        df["legal_sent_date"] = df["legal_sent_date"].fillna(date.today()).astype(str)

    # LGPD: não armazenar nome nem telefone
    df["client_name"] = None
    df["phone"] = None

    if "email" not in df.columns:
        df["email"] = None

    df = df[df["contract_id"].str.len() > 0].copy()
    return df[["contract_id", "client_name", "phone", "email", "base_total", "legal_sent_date"]]

# =========================
# UPSERTS / INSERTS
# =========================
def upsert_debtors(df_debtors: pd.DataFrame, actor: str):
    conn = get_conn()
    cur = conn.cursor()

    for r in df_debtors.to_dict("records"):
        cid = r["contract_id"]

        cur.execute("SELECT contract_id FROM contracts WHERE contract_id = ?", (cid,))
        exists = cur.fetchone()

        if exists:
            cur.execute("""
                UPDATE contracts
                   SET phone = NULL,
                       email = ?,
                       base_total = ?,
                       qtd_mensalidades = ?,
                       updated_at = ?
                 WHERE contract_id = ?
            """, (
                r["email"],
                float(r["base_total"]),
                int(r.get("qtd_mensalidades", 0) or 0),
                now_iso(),
                cid
            ))
        else:
            cur.execute("""
                INSERT INTO contracts (
                    contract_id, client_name, phone, email,
                    base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
                    status, assigned_to, is_legal, legal_sent_date,
                    created_at, updated_at
                )
                VALUES (?, NULL, NULL, ?, ?, ?, 0, 0, 0, 0, 'EM_ABERTO', NULL, 0, NULL, ?, ?)
            """, (
                cid,
                r["email"],
                float(r["base_total"]),
                int(r.get("qtd_mensalidades", 0) or 0),
                now_iso(),
                now_iso()
            ))

    conn.commit()
    conn.close()
    recompute_aggregates_for_contracts(df_debtors["contract_id"].unique().tolist())
    audit_log("import_debtors", actor, entity="contracts", entity_id=str(len(df_debtors)), details={"rows": int(len(df_debtors))})

def upsert_legal_contracts(df_legal: pd.DataFrame, actor: str):
    conn = get_conn()
    cur = conn.cursor()

    for r in df_legal.to_dict("records"):
        cid = r["contract_id"]
        sent = r["legal_sent_date"]

        cur.execute("SELECT contract_id FROM contracts WHERE contract_id = ?", (cid,))
        exists = cur.fetchone()

        if exists:
            cur.execute("""
                UPDATE contracts
                   SET phone = NULL,
                       email = COALESCE(?, email),
                       base_total = CASE WHEN ? > 0 THEN ? ELSE base_total END,
                       is_legal = 1,
                       legal_fee = ?,
                       legal_sent_date = ?,
                       assigned_to = 'jessica',
                       updated_at = ?
                 WHERE contract_id = ?
            """, (
                r["email"],
                float(r["base_total"]), float(r["base_total"]),
                JURIDICO_TAXA, sent, now_iso(), cid
            ))
        else:
            cur.execute("""
                INSERT INTO contracts (
                    contract_id, client_name, phone, email,
                    base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
                    status, assigned_to, is_legal, legal_sent_date,
                    created_at, updated_at
                )
                VALUES (?, NULL, NULL, ?, ?, 0, ?, 0, 0, 0, 'EM_ABERTO', 'jessica', 1, ?, ?, ?)
            """, (
                cid, r["email"],
                float(r["base_total"]), JURIDICO_TAXA,
                sent, now_iso(), now_iso()
            ))

    conn.commit()
    conn.close()
    recompute_aggregates_for_contracts(df_legal["contract_id"].unique().tolist())
    audit_log("import_legal", actor, entity="contracts_legal", entity_id=str(len(df_legal)), details={"rows": int(len(df_legal)), "fee": JURIDICO_TAXA})

def insert_payments(df_pay: pd.DataFrame, actor: str):
    """
    Cria contrato placeholder se não existir.
    """
    df_pay = df_pay.copy()
    df_pay["contract_id"] = clean_contract_id(df_pay["contract_id"])

    conn = get_conn()
    cur = conn.cursor()

    contract_ids = df_pay["contract_id"].dropna().unique().tolist()
    if contract_ids:
        marks = ",".join(["?"] * len(contract_ids))
        cur.execute(f"SELECT contract_id FROM contracts WHERE contract_id IN ({marks})", tuple(contract_ids))
        existing = {r[0] for r in cur.fetchall()}

        missing = [cid for cid in contract_ids if cid not in existing]
        if missing:
            now = now_iso()
            placeholders = [
                (
                    cid, None, None, None,
                    0.0, 0, 0.0, 0.0, 0.0, 0.0,
                    "EM_ABERTO", None, 0, None,
                    now, now
                )
                for cid in missing
            ]
            cur.executemany("""
                INSERT INTO contracts (
                    contract_id, client_name, phone, email,
                    base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
                    status, assigned_to, is_legal, legal_sent_date,
                    created_at, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, placeholders)

    imported_at = now_iso()
    payload = []
    for r in df_pay.to_dict("records"):
        payload.append((
            r["contract_id"],
            r["payment_date"],
            float(r["amount"]),
            r.get("payment_type", None),
            imported_at,
            r.get("raw_ref", None),
        ))

    cur.executemany("""
        INSERT INTO payments (contract_id, payment_date, amount, payment_type, imported_at, raw_ref)
        VALUES (?, ?, ?, ?, ?, ?)
    """, payload)

    conn.commit()
    conn.close()
    recompute_aggregates_for_contracts(list(set(contract_ids)))
    audit_log("import_payments", actor, entity="payments", entity_id=str(len(df_pay)), details={"rows": int(len(df_pay))})

# =========================
# DATAFRAME QUERIES (com cache leve)
# =========================
@st.cache_data(ttl=10)
def df_contracts(where_sql="", params=()):
    rows = fetch_all(f"""
        SELECT
            contract_id, email,
            base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
            status, assigned_to, is_legal, legal_sent_date,
            last_contact_date, next_action_date
        FROM contracts
        {where_sql}
    """, params)

    cols = [
        "contract_id", "email",
        "base_total", "qtd_mensalidades", "legal_fee", "total_effective", "total_paid", "saldo",
        "status", "assigned_to", "is_legal", "legal_sent_date",
        "last_contact_date", "next_action_date"
    ]
    return pd.DataFrame(rows, columns=cols)

@st.cache_data(ttl=10)
def df_promises(where_sql="", params=()):
    rows = fetch_all(f"""
        SELECT id, contract_id, promise_date, promise_datetime, amount, pay_channel, needs_pix_link, reminder_minutes, created_by, status, fulfilled_date, created_at
        FROM promises
        {where_sql}
    """, params)
    return pd.DataFrame(rows, columns=["id", "contract_id", "promise_date", "promise_datetime", "amount", "pay_channel", "needs_pix_link", "reminder_minutes", "created_by", "status", "fulfilled_date", "created_at"])

@st.cache_data(ttl=10)
def df_payments(where_sql="", params=()):
    rows = fetch_all(f"""
        SELECT id, contract_id, payment_date, amount, payment_type, imported_at, raw_ref
        FROM payments
        {where_sql}
    """, params)
    return pd.DataFrame(rows, columns=["id", "contract_id", "payment_date", "amount", "payment_type", "imported_at", "raw_ref"])

@st.cache_data(ttl=10)
def df_interactions(where_sql="", params=()):
    rows = fetch_all(f"""
        SELECT id, contract_id, contact_date, channel, outcome, notes, created_by, next_action_date, created_at
        FROM interactions
        {where_sql}
    """, params)
    return pd.DataFrame(rows, columns=["id", "contract_id", "contact_date", "channel", "outcome", "notes", "created_by", "next_action_date", "created_at"])

# =========================
# KPI HELPERS
# =========================
def month_payments_stats(mkey: str):
    start = f"{mkey}-01"
    y, m = map(int, mkey.split("-"))
    end_dt = date(y + 1, 1, 1) if m == 12 else date(y, m + 1, 1)
    end = end_dt.isoformat()

    rows = fetch_all("""
        SELECT p.amount, c.base_total, COALESCE(c.qtd_mensalidades,0)
          FROM payments p
          LEFT JOIN contracts c ON c.contract_id = p.contract_id
         WHERE date(p.payment_date) >= date(?) AND date(p.payment_date) < date(?)
    """, (start, end))

    total_val = 0.0
    mens_eq = 0.0

    for amount, base_total, qtd_m in rows:
        a = float(amount or 0)
        total_val += a

        bt = float(base_total or 0)
        qm = int(qtd_m or 0)

        if bt > 0 and qm > 0:
            vm = bt / qm
            mens_eq += (a / vm) if vm > 0 else 1.0
        else:
            mens_eq += 1.0

    return float(mens_eq), float(total_val)

def kpis_global():
    dfc = df_contracts()
    inad = float(dfc["saldo"].sum()) if not dfc.empty else 0.0
    rec_total = float(dfc["total_paid"].sum()) if not dfc.empty else 0.0

    mk = month_key()
    mens_mes, rec_mes = month_payments_stats(mk)

    dprom = df_promises("WHERE status = 'EM_ABERTO'")
    prom_abertas = int(len(dprom))

    jur = dfc[dfc["is_legal"] == 1] if not dfc.empty else pd.DataFrame()
    jur_saldo = float(jur["saldo"].sum()) if not jur.empty else 0.0
    jur_count = int(len(jur)) if not jur.empty else 0

    return {
        "inad": inad,
        "rec_total": rec_total,
        "rec_mes": rec_mes,
        "mens_mes": mens_mes,
        "prom_abertas": prom_abertas,
        "jur_saldo": jur_saldo,
        "jur_count": jur_count
    }

def aging_buckets(dfc: pd.DataFrame):
    buckets = pd.cut(
        dfc["saldo"],
        bins=[-0.01, 0, 199.99, 399.99, 599.99, float("inf")],
        labels=["0", "1-199", "200-399", "400-599", "600+"]
    )
    return buckets.value_counts().sort_index()
# =========================
# BLOCO 3/4
# =========================
# =========================
# ACTION PANEL (LGPD: sem nome e sem telefone)
# =========================
def contract_actions_panel(dfc_row: dict, can_manage_legal: bool):
    cid = dfc_row["contract_id"]

    st.markdown(f"### 🧾 Contrato **{cid}**")
    st.write(f"**Email:** {dfc_row.get('email') or '-'}")
    st.write(f"**Saldo:** {fmt_money(float(dfc_row.get('saldo') or 0))}  |  **Status:** {dfc_row.get('status')}")

    # Registrar contato
    with st.expander("📌 Registrar contato / atendimento", expanded=True):
        c1, c2, c3 = st.columns([1, 1, 2])
        with c1:
            channel = st.selectbox("Canal", ["WhatsApp","Ligação","Presencial","Email","Outro"], key=f"ch_{cid}")
        with c2:
            outcome = st.selectbox("Resultado", ["Sem resposta","Promessa","Negociação","Quitado","Ameaça","Outros"], key=f"out_{cid}")
        with c3:
            next_action = st.date_input("Próximo retorno", value=date.today(), key=f"nx_{cid}")

        notes = st.text_area("Observações", key=f"nt_{cid}", height=90)

        if st.button("Salvar contato", key=f"btn_ct_{cid}"):

            execute("""
                INSERT INTO interactions
                (contract_id, contact_date, channel, outcome, notes, created_by, next_action_date, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                cid,
                now_iso(),
                channel,
                outcome,
                notes,
                st.session_state.user,
                next_action.isoformat(),
                now_iso()
            ))
            audit_log("interaction_create", st.session_state.user, entity="contract", entity_id=cid, details={"channel": channel, "outcome": outcome})

            execute("""
                UPDATE contracts
                   SET last_contact_date = ?,
                       next_action_date = ?,
                       updated_at = ?
                 WHERE contract_id = ?
            """, (
                today_iso(),
                next_action.isoformat(),
                now_iso(),
                cid
            ))

            assigned = dfc_row.get("assigned_to") or st.session_state.user
            due_dt = to_local_naive(datetime.combine(next_action, time(9, 0)))

            notes_resume = clip_text(notes, 60)
            task_title = f"Follow-up ({channel} / {outcome})"
            if notes_resume:
                task_title += f" — {notes_resume}"

            last_i = fetch_one("""
                SELECT id FROM interactions
                 WHERE contract_id = ?
                 ORDER BY id DESC LIMIT 1
            """, (cid,))
            interaction_id = int(last_i[0]) if last_i else None

            create_task(
                assigned_to=assigned,
                due_dt=due_dt,
                title=task_title,
                created_by=st.session_state.user,
                contract_id=cid,
                notes=task_title,
                source_interaction_id=interaction_id
            )

            st.success("Contato registrado e compromisso criado na agenda ✅")
            st.rerun()

    # Promessa
    with st.expander("📅 Registrar promessa (com agenda)", expanded=False):
        pdate = st.date_input("Data", value=date.today(), key=f"pd_{cid}")
        ptime = st.time_input("Horário", value=time(9, 0), key=f"pt_{cid}")
        pval = st.number_input("Valor prometido", min_value=0.0, step=10.0, key=f"pv_{cid}")
        channel_p = st.selectbox("Forma prevista", ["PIX", "Cartão", "Boleto", "Dinheiro", "Outro"], index=0, key=f"pc_{cid}")

        if st.button("Salvar promessa", key=f"btn_pr_{cid}"):
            if pval <= 0:
                st.error("Informe um valor maior que zero.")
            else:
                promise_dt = to_local_naive(datetime.combine(pdate, ptime))
                needs_pix = 1 if channel_p == "PIX" else 0

                execute("""
                    INSERT INTO promises (contract_id, promise_date, promise_datetime, amount, pay_channel, needs_pix_link, reminder_minutes, created_by, status, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, 60, ?, 'EM_ABERTO', ?)
                """, (cid, pdate.isoformat(), promise_dt.isoformat(timespec="seconds"), float(pval), channel_p, needs_pix, st.session_state.user, now_iso()))
                audit_log("promise_create", st.session_state.user, entity="contract", entity_id=cid, details={"amount": float(pval), "channel": channel_p})

                execute(
                    "UPDATE contracts SET status = 'PROMESSA', next_action_date = ?, updated_at = ? WHERE contract_id = ?",
                    (pdate.isoformat(), now_iso(), cid)
                )

                assigned = dfc_row.get("assigned_to") or st.session_state.user
                title = "Gerar link PIX (sistema oficial) e enviar no WhatsApp" if channel_p == "PIX" else f"Cumprir promessa ({channel_p}) / acompanhar pagamento"
                create_task(assigned_to=assigned, due_dt=promise_dt, title=title, created_by=st.session_state.user, contract_id=cid, notes=title)

                st.success("Promessa registrada + compromisso criado na agenda ✅")
                st.rerun()

    # Status
    with st.expander("🧩 Atualizar status do contrato", expanded=False):
        status_list = ["EM_ABERTO", "NEGOCIANDO", "PROMESSA", "QUITADO", "NEGATIVADO", "CANCELADO"]
        current_status = dfc_row.get("status") or "EM_ABERTO"
        idx = status_list.index(current_status) if current_status in status_list else 0
        new_status = st.selectbox("Status", status_list, index=idx, key=f"st_{cid}")

        if st.button("Atualizar status", key=f"btn_st_{cid}"):
            execute("UPDATE contracts SET status = ?, updated_at = ? WHERE contract_id = ?", (new_status, now_iso(), cid))
            audit_log("status_update", st.session_state.user, entity="contract", entity_id=cid, details={"to": new_status})
            st.success("Status atualizado ✅")
            st.rerun()

    # Jurídico
    if can_manage_legal:
        with st.expander("⚖️ Gestão Jurídico (Supervisão/Admin)", expanded=False):
            is_legal = int(dfc_row.get("is_legal") or 0)
            if is_legal == 0:
                if st.button("Enviar para Jurídico (Jéssica) + taxa", key=f"btn_to_legal_{cid}"):
                    execute("""
                        UPDATE contracts
                           SET is_legal = 1,
                               legal_fee = ?,
                               legal_sent_date = ?,
                               assigned_to = 'jessica',
                               status = 'EM_ABERTO',
                               updated_at = ?
                         WHERE contract_id = ?
                    """, (JURIDICO_TAXA, today_iso(), now_iso(), cid))
                    recompute_aggregates_for_contracts([cid])
                    audit_log("send_to_legal", st.session_state.user, entity="contract", entity_id=cid, details={"fee": JURIDICO_TAXA})
                    st.success("Enviado para jurídico ✅")
                    st.rerun()
            else:
                if st.button("Retirar do Jurídico (voltar regras automáticas)", key=f"btn_from_legal_{cid}"):
                    execute("""
                        UPDATE contracts
                           SET is_legal = 0,
                               legal_fee = 0,
                               legal_sent_date = NULL,
                               assigned_to = NULL,
                               updated_at = ?
                         WHERE contract_id = ?
                    """, (now_iso(), cid))
                    recompute_aggregates_for_contracts([cid])
                    audit_log("remove_from_legal", st.session_state.user, entity="contract", entity_id=cid)
                    st.success("Retirado do jurídico ✅")
                    st.rerun()

# =========================
# INIT + AUTH
# =========================
init_db()
ensure_default_users()

if "auth" not in st.session_state:
    st.session_state.auth = False
if "user" not in st.session_state:
    st.session_state.user = None

def do_logout():
    st.session_state.auth = False
    st.session_state.user = None
    st.session_state.role = None
    st.session_state.display_name = None
    st.session_state.must_change_pw = 0
    st.rerun()

if not st.session_state.auth:
    st.subheader("🔐 Login do Sistema")
    colA, colB = st.columns([1, 1])

    with colA:
        username = st.text_input("Usuário", key="login_user").strip()
        password = st.text_input("Senha", type="password", key="login_pw")
        if st.button("Entrar", key="btn_login"):
            row = fetch_one("SELECT username, display_name, role, password_hash, must_change_pw FROM users WHERE username = ?", (username,))
            if not row:
                st.error("Usuário não encontrado.")
            else:
                u, dn, role, pwh, must_change = row
                if verify_pw(password, pwh):
                    st.session_state.auth = True
                    st.session_state.user = u
                    st.session_state.role = role
                    st.session_state.display_name = dn
                    st.session_state.must_change_pw = int(must_change)
                    audit_log("login_success", u)
                    st.rerun()
                else:
                    audit_log("login_failed", username, details={"reason": "bad_password"})
                    st.error("Senha incorreta.")

    with colB:
        st.info(
            "Usuários padrão:\n"
            "- admin (Administrador)\n"
            "- rafael (Diretor)\n"
            "- fabiana (Supervisora)\n"
            "- elisa (Operadora)\n"
            "- jessica (Jurídico)\n\n"
            "Senha inicial: **1234** (troca obrigatória no 1º acesso)."
        )
    st.stop()

st.sidebar.markdown(f"**Usuário:** {st.session_state.display_name}")
st.sidebar.markdown(f"**Perfil:** `{st.session_state.role}`")
st.sidebar.button("Sair", on_click=do_logout)

# Notificações de agenda (sidebar)
show_notifications(st.session_state.user, st.session_state.role)

# troca obrigatória
if st.session_state.get("must_change_pw", 0) == 1:
    st.warning("⚠️ Primeiro acesso: altere sua senha para continuar.")
    new1 = st.text_input("Nova senha", type="password", key="pw_new1")
    new2 = st.text_input("Confirmar nova senha", type="password", key="pw_new2")
    if st.button("Salvar nova senha", key="btn_save_pw"):
        if not new1 or len(new1) < 6:
            st.error("A senha precisa ter pelo menos 6 caracteres.")
        elif new1 != new2:
            st.error("As senhas não conferem.")
        else:
            execute(
                "UPDATE users SET password_hash = ?, must_change_pw = 0 WHERE username = ?",
                (hash_pw(new1), st.session_state.user)
            )
            audit_log("password_changed", st.session_state.user)
            st.session_state.must_change_pw = 0
            st.success("Senha atualizada! ✅")
            st.rerun()
    st.stop()

ROLE = st.session_state.role
USER = st.session_state.user

# =========================
# TEMPLATES
# =========================
def template_devedores_csv_bytes():
    df = pd.DataFrame(columns=["contrato", "total", "mensalidades", "email"])
    bio = io.StringIO()
    df.to_csv(bio, index=False)
    return bio.getvalue().encode("utf-8")

def template_pagamentos_csv_bytes():
    df = pd.DataFrame(columns=["contrato", "data", "valor pago", "tipo", "referencia"])
    bio = io.StringIO()
    df.to_csv(bio, index=False)
    return bio.getvalue().encode("utf-8")

def template_juridico_csv_bytes():
    df = pd.DataFrame(columns=["contrato", "email", "total", "data_envio"])
    bio = io.StringIO()
    df.to_csv(bio, index=False)
    return bio.getvalue().encode("utf-8")

st.sidebar.divider()
st.sidebar.subheader("📥 Modelos (opcional)")
st.sidebar.download_button("Modelo - Devedores (CSV)", template_devedores_csv_bytes(), "modelo_devedores.csv", "text/csv")
st.sidebar.download_button("Modelo - Pagamentos (CSV)", template_pagamentos_csv_bytes(), "modelo_pagamentos.csv", "text/csv")
st.sidebar.download_button("Modelo - Jurídico (CSV)", template_juridico_csv_bytes(), "modelo_juridico.csv", "text/csv")

# =========================
# EDITAR / EXCLUIR PAGAMENTOS
# =========================
def can_edit_payments(role: str, user: str) -> bool:
    return has_perm(role, user, "manage_payments")

def payment_belongs_to_juridico(payment_id: int) -> bool:
    row = fetch_one("""
        SELECT c.is_legal
          FROM payments p
          JOIN contracts c ON c.contract_id = p.contract_id
         WHERE p.id = ?
    """, (int(payment_id),))
    if not row:
        return False
    return int(row[0] or 0) == 1

def update_payment(payment_id: int, new_date: str, new_amount: float, new_type: Optional[str], new_ref: Optional[str]):
    row = fetch_one("SELECT contract_id FROM payments WHERE id = ?", (int(payment_id),))
    if not row:
        return
    cid = row[0]
    execute("""
        UPDATE payments
           SET payment_date = ?, amount = ?, payment_type = ?, raw_ref = ?
         WHERE id = ?
    """, (new_date, float(new_amount), new_type, new_ref, int(payment_id)))
    recompute_aggregates_for_contracts([cid])
    audit_log("payment_update", USER, entity="payment", entity_id=str(payment_id), details={"contract_id": cid, "amount": float(new_amount), "date": new_date})

def delete_payment(payment_id: int):
    row = fetch_one("SELECT contract_id FROM payments WHERE id = ?", (int(payment_id),))
    if not row:
        return
    cid = row[0]
    execute("DELETE FROM payments WHERE id = ?", (int(payment_id),))
    recompute_aggregates_for_contracts([cid])
    audit_log("payment_delete", USER, entity="payment", entity_id=str(payment_id), details={"contract_id": cid})

# =========================
# AGENDA UI
# =========================
def agenda_ui(role: str, user: str):
    if not has_perm(role, user, "manage_tasks"):
        st.info("Sem permissão para acessar a agenda.")
        return

    st.markdown("### 🗓️ Agenda / Compromissos")

    with st.expander("🧹 Manutenção da Agenda (tarefas antigas)", expanded=False):
        st.caption("Isso ajuda as tarefas antigas que ficaram só como “follow-up” a puxarem anotação do histórico.")
        if st.button("Rodar backfill de tarefas antigas (PENDENTES)", key=f"btn_backfill_{role}_{user}"):
            n = backfill_legacy_tasks(max_rows=5000)
            audit_log("tasks_backfill", user, entity="tasks", entity_id=str(n), details={"updated": int(n)})
            st.success(f"Backfill aplicado ✅ Atualizadas: {n} tarefa(s).")
            st.rerun()

    df = tasks_for_user(user, role)
    if df.empty:
        st.info("Nenhum compromisso pendente.")
        return

    df["quando"] = df["due_datetime"].apply(parse_dt)
    df = df[df["quando"].notna()].copy()
    if df.empty:
        st.info("Nenhum compromisso válido (datas inválidas).")
        return

    now = local_naive_now()
    df["quando"] = df["quando"].apply(to_local_naive)

    df["data"] = df["quando"].apply(lambda d: d.date())
    df["hora"] = df["quando"].apply(lambda d: d.strftime("%H:%M"))
    df["atraso_min"] = df["quando"].apply(lambda d: int((now - d).total_seconds() // 60))
    df["status_alerta"] = df["quando"].apply(
        lambda d: "ATRASADO" if d < now
        else ("HOJE" if d.date() == date.today() else "FUTURO")
    )

    df["titulo_resolvido"] = df.apply(lambda r: resolve_task_title(r.to_dict()), axis=1)

    show_cols = ["id", "assigned_to", "data", "hora", "status_alerta", "titulo_resolvido", "contract_id"]
    st.dataframe(df[show_cols].sort_values(["status_alerta", "data", "hora"]), use_container_width=True)

    st.divider()
    st.markdown("#### ✅ Marcar tarefa")
    t_id = st.number_input("ID da tarefa", min_value=1, step=1, key=f"task_id_{role}_{user}")
    c1, c2 = st.columns(2)
    with c1:
        if st.button("Marcar como FEITO", key=f"task_done_{role}_{user}"):
            mark_task(int(t_id), "FEITO")
            audit_log("task_done", user, entity="task", entity_id=str(t_id))
            st.success("Tarefa marcada como feita ✅")
            st.rerun()
    with c2:
        if st.button("Cancelar tarefa", key=f"task_cancel_{role}_{user}"):
            mark_task(int(t_id), "CANCELADO")
            audit_log("task_cancel", user, entity="task", entity_id=str(t_id))
            st.success("Tarefa cancelada ✅")
            st.rerun()

# =========================
# PAGAMENTOS UI (EDIT/DELETE)
# =========================
def payments_manage_ui(role: str, user: str, only_juridico: bool = False):
    if not can_edit_payments(role, user):
        st.info("Sem permissão para editar/excluir pagamentos.")
        return

    st.markdown("### 🧾 Gerenciar Pagamentos (editar/excluir)")

    cid = st.text_input("Filtrar por contrato (opcional)", key=f"pay_filter_{role}_{user}").strip()
    d1 = st.date_input("Data inicial", value=date.today().replace(day=1), key=f"pay_d1_{role}_{user}")
    d2 = st.date_input("Data final", value=date.today(), key=f"pay_d2_{role}_{user}")

    where = "WHERE date(payment_date) BETWEEN date(?) AND date(?)"
    params = [d1.isoformat(), d2.isoformat()]

    if cid:
        where += " AND contract_id = ?"
        params.append(cid)

    dfp = df_payments(f"{where} ORDER BY date(payment_date) DESC, id DESC", tuple(params))
    if dfp.empty:
        st.info("Nenhum pagamento encontrado nesse filtro.")
        return

    if only_juridico:
        legal_ids = fetch_all("""
            SELECT p.id
              FROM payments p
              JOIN contracts c ON c.contract_id = p.contract_id
             WHERE c.is_legal = 1
               AND date(p.payment_date) BETWEEN date(?) AND date(?)
        """, (d1.isoformat(), d2.isoformat()))
        legal_ids = {int(x[0]) for x in legal_ids}
        dfp = dfp[dfp["id"].astype(int).isin(legal_ids)].copy()
        if dfp.empty:
            st.info("Nenhum pagamento jurídico encontrado nesse filtro.")
            return

    dfp["valor_fmt"] = dfp["amount"].apply(fmt_money)
    st.dataframe(
        dfp[["id", "contract_id", "payment_date", "valor_fmt", "payment_type", "raw_ref", "imported_at"]],
        use_container_width=True
    )

    st.divider()
    st.markdown("#### ✏️ Editar pagamento")
    pay_id = st.number_input("ID do pagamento", min_value=1, step=1, key=f"pay_id_{role}_{user}")
    row = fetch_one("SELECT id, contract_id, payment_date, amount, payment_type, raw_ref FROM payments WHERE id = ?", (int(pay_id),))
    if row:
        _, pcid, pdate, pamt, ptype, pref = row

        if role == "juridico" and user == "jessica" and not payment_belongs_to_juridico(int(pay_id)):
            st.error("Você só pode editar/excluir pagamentos de contratos do Jurídico.")
            return

        c1, c2, c3, c4 = st.columns(4)
        with c1:
            new_date = st.date_input("Data", value=pd.to_datetime(pdate).date(), key=f"pay_newdate_{pay_id}").isoformat()
        with c2:
            new_amount = st.number_input("Valor", min_value=0.01, value=float(pamt), step=10.0, key=f"pay_newamt_{pay_id}")
        with c3:
            new_type = st.text_input("Tipo", value=(ptype or ""), key=f"pay_newtype_{pay_id}").strip() or None
        with c4:
            new_ref = st.text_input("Referência", value=(pref or ""), key=f"pay_newref_{pay_id}").strip() or None

        if st.button("Salvar edição", key=f"pay_save_{pay_id}"):
            update_payment(int(pay_id), new_date, float(new_amount), new_type, new_ref)
            st.success("Pagamento atualizado ✅ (saldos recalculados)")
            st.rerun()

        st.divider()
        st.markdown("#### 🗑️ Excluir pagamento")
        if st.button("Excluir definitivamente", key=f"pay_del_{pay_id}"):
            delete_payment(int(pay_id))
            st.success("Pagamento excluído ✅ (saldos recalculados)")
            st.rerun()
    else:
        st.caption("Digite um ID válido para editar/excluir.")
# =========================
# BLOCO 4/4
# =========================
# =========================
# PÁGINAS: IMPORT / CARTEIRA / JURÍDICO / PROMESSAS / METAS / USUÁRIOS / AUDITORIA
# =========================
def render_importacoes(role: str, user: str):
    if not has_perm(role, user, "import_data"):
        st.info("Sem permissão para importar dados.")
        return

    st.markdown("### 📥 Importar Base de Devedores (LGPD: sem nomes e sem telefone)")
    up1 = st.file_uploader("Enviar planilha de devedores (CSV/XLSX)", type=["csv", "xlsx"], key=f"up_devedores_{role}_{user}")
    if up1 is not None:
        df_raw = read_uploaded_file(up1)
        df_ok = validate_debtors_df(df_raw)
        st.write("Prévia:")
        prev = df_ok.copy()
        prev["base_total"] = prev["base_total"].apply(fmt_money)
        st.dataframe(prev.head(80), use_container_width=True)

        if st.button("Confirmar importação de devedores", key=f"btn_imp_devedores_{role}_{user}"):
            upsert_debtors(df_ok, actor=user)
            st.cache_data.clear()
            st.success(f"✅ Importação concluída: {len(df_ok)} registros.")
            st.rerun()

    st.divider()
    st.markdown("### 💰 Importar Pagamentos (corrige contratos inexistentes)")
    up2 = st.file_uploader("Enviar planilha de pagamentos (CSV/XLSX)", type=["csv", "xlsx"], key=f"up_pagamentos_{role}_{user}")
    if up2 is not None:
        df_raw = read_uploaded_file(up2)
        df_ok = validate_payments_df(df_raw)
        st.write("Prévia:")
        prev = df_ok.copy()
        prev["amount"] = prev["amount"].apply(fmt_money)
        st.dataframe(prev.head(120), use_container_width=True)

        if st.button("Confirmar importação de pagamentos", key=f"btn_imp_pag_{role}_{user}"):
            insert_payments(df_ok, actor=user)
            st.cache_data.clear()
            st.success(f"✅ Pagamentos importados: {len(df_ok)} lançamentos.")
            st.rerun()

    st.divider()
    st.markdown("### ⚖️ Importar contratos do Jurídico (carteira da Jéssica)")
    up3 = st.file_uploader("Enviar planilha do jurídico (CSV/XLSX)", type=["csv", "xlsx"], key=f"up_juridico_{role}_{user}")
    if up3 is not None:
        df_raw = read_uploaded_file(up3)
        df_ok = validate_legal_df(df_raw)
        st.write("Prévia:")
        prev = df_ok.copy()
        prev["base_total"] = prev["base_total"].apply(fmt_money)
        st.dataframe(prev.head(80), use_container_width=True)

        if st.button("Confirmar importação do jurídico", key=f"btn_imp_jur_{role}_{user}"):
            upsert_legal_contracts(df_ok, actor=user)
            st.cache_data.clear()
            st.success(f"✅ Jurídico importado: {len(df_ok)} contratos (taxa aplicada).")
            st.rerun()

    st.divider()
    st.markdown("### 🔁 Recalcular tudo (manutenção)")
    if st.button("Recalcular agregados e promessas", key=f"btn_recalc_all_{role}_{user}"):
        recompute_aggregates_for_contracts(None)
        st.cache_data.clear()
        audit_log("recompute_all", user)
        st.success("Recalculo concluído ✅")
        st.rerun()

def render_carteira(role: str, user: str):
    if not has_perm(role, user, "manage_portfolio"):
        st.info("Sem permissão para acessar a carteira.")
        return

    st.markdown("### 📂 Carteira Geral (filtros + ações)")
    dfc = df_contracts()
    if dfc.empty:
        st.info("Importe a base para visualizar a carteira.")
        return

    colf1, colf2, colf3, colf4 = st.columns(4)
    with colf1:
        f_user = st.selectbox("Responsável", ["(Todos)", "elisa", "jessica"], index=0, key=f"f_user_{role}_{user}")
    with colf2:
        f_status = st.selectbox("Status", ["(Todos)", "EM_ABERTO", "NEGOCIANDO", "PROMESSA", "QUITADO", "NEGATIVADO", "CANCELADO"], index=0, key=f"f_status_{role}_{user}")
    with colf3:
        f_legal = st.selectbox("Jurídico", ["(Todos)", "Somente Jurídico", "Somente Não Jurídico"], index=0, key=f"f_legal_{role}_{user}")
    with colf4:
        f_min = st.number_input("Saldo mínimo", min_value=0.0, step=50.0, value=0.0, key=f"f_min_{role}_{user}")

    dff = dfc.copy()
    if f_user != "(Todos)":
        dff = dff[dff["assigned_to"] == f_user]
    if f_status != "(Todos)":
        dff = dff[dff["status"] == f_status]
    if f_legal == "Somente Jurídico":
        dff = dff[dff["is_legal"] == 1]
    elif f_legal == "Somente Não Jurídico":
        dff = dff[dff["is_legal"] == 0]
    dff = dff[dff["saldo"] >= float(f_min)]

    dff["risco"] = dff["saldo"].apply(calc_risco)
    view = dff[["contract_id", "saldo", "status", "assigned_to", "is_legal", "legal_sent_date", "risco", "next_action_date"]].copy()
    view["saldo"] = view["saldo"].apply(fmt_money)
    st.dataframe(view.sort_values("saldo", ascending=False), use_container_width=True)

    st.divider()
    st.markdown("### 🔎 Abrir contrato (ações)")
    cid = st.text_input("Digite o número do contrato", key=f"open_cid_{role}_{user}").strip()
    if cid:
        row = fetch_one("""
            SELECT contract_id, email,
                   base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
                   status, assigned_to, is_legal, legal_sent_date
            FROM contracts WHERE contract_id = ?
        """, (cid,))
        if not row:
            st.error("Contrato não encontrado.")
        else:
            keys = ["contract_id", "email", "base_total", "qtd_mensalidades", "legal_fee", "total_effective", "total_paid", "saldo", "status", "assigned_to", "is_legal", "legal_sent_date"]
            rec = dict(zip(keys, row))
            contract_actions_panel(rec, can_manage_legal=has_perm(role, user, "manage_legal"))

            st.markdown("#### 🧾 Histórico (últimos atendimentos)")
            hist = df_interactions("WHERE contract_id = ? ORDER BY datetime(contact_date) DESC LIMIT 20", (cid,))
            if hist.empty:
                st.info("Sem histórico ainda.")
            else:
                st.dataframe(hist, use_container_width=True)

def render_juridico_visao(role: str, user: str):
    if not has_perm(role, user, "manage_legal"):
        st.info("Sem permissão para gestão do jurídico.")
        return

    st.markdown("### ⚖️ Jurídico - Gestão e Prazos")
    dfj = df_contracts("WHERE is_legal = 1")
    if dfj.empty:
        st.info("Nenhum contrato no jurídico.")
        return

    def _dias_no_jur(x):
        if not x:
            return None
        dt = pd.to_datetime(x, errors="coerce")
        if pd.isna(dt):
            return None
        return (date.today() - dt.date()).days

    dfj["dias_no_juridico"] = dfj["legal_sent_date"].apply(_dias_no_jur)
    dfj["dias_restantes"] = dfj["dias_no_juridico"].apply(lambda d: max(JURIDICO_PRAZO_DIAS - d, 0) if d is not None else None)
    dfj["atrasado_prazo"] = dfj["dias_restantes"].apply(lambda x: 1 if (x is not None and x <= 0) else 0)

    c1, c2, c3 = st.columns(3)
    c1.metric("Qtd jurídico", int(len(dfj)))
    c2.metric("Saldo jurídico", fmt_money(float(dfj["saldo"].sum())))
    c3.metric("Fora do prazo (<=0)", int(dfj["atrasado_prazo"].sum()))

    view = dfj[["contract_id", "saldo", "status", "assigned_to", "dias_restantes", "legal_sent_date"]].copy()
    view["saldo"] = view["saldo"].apply(fmt_money)
    st.dataframe(view.sort_values("dias_restantes", ascending=True), use_container_width=True)

def render_promessas(role: str, user: str):
    if not has_perm(role, user, "manage_portfolio"):
        st.info("Sem permissão para visualizar promessas.")
        return

    st.markdown("### 📅 Promessas (visão geral)")
    dprom = df_promises("ORDER BY date(promise_date) ASC")
    if dprom.empty:
        st.info("Sem promessas registradas.")
        return

    view = dprom[["id", "contract_id", "promise_date", "promise_datetime", "amount", "pay_channel", "status", "created_by"]].copy()
    view["amount"] = view["amount"].apply(fmt_money)
    st.dataframe(view, use_container_width=True)

def render_metas(role: str, user: str):
    if not has_perm(role, user, "manage_goals"):
        st.info("Sem permissão para definir metas.")
        return

    st.markdown("### 🎯 Definir metas do mês (mensalidades e valor)")
    mk = month_key()
    goal = get_goal(mk)

    c1, c2 = st.columns(2)
    with c1:
        meta_m = st.number_input("Meta mensalidades (equivalentes)", min_value=0, step=1, value=int(goal["meta_mensalidades"]), key=f"meta_m_{role}_{user}")
    with c2:
        meta_v = st.number_input("Meta valor (R$)", min_value=0.0, step=100.0, value=float(goal["meta_valor"]), key=f"meta_v_{role}_{user}")

    if st.button("Salvar metas do mês", key=f"btn_save_goal_{role}_{user}"):
        upsert_goal(mk, int(meta_m), float(meta_v), user)
        audit_log("goals_update", user, entity="goals", entity_id=mk, details={"meta_m": int(meta_m), "meta_v": float(meta_v)})
        st.success("Metas atualizadas ✅")
        st.rerun()

def render_usuarios_e_permissoes(role: str, user: str):
    if not has_perm(role, user, "manage_users"):
        st.info("Sem permissão para gestão de usuários.")
        return

    st.markdown("## 👥 Gestão de Usuários e Permissões")

    users = fetch_all("SELECT username, display_name, role, must_change_pw, COALESCE(permissions,'') FROM users ORDER BY username")
    df_users = pd.DataFrame(users, columns=["Usuário", "Nome", "Perfil", "Troca obrigatória", "Permissões (extras)"])
    st.dataframe(df_users, use_container_width=True)

    st.divider()
    st.markdown("### 🧩 Alterar role/permissões (Admin/Supervisora)")

    pick = st.selectbox("Selecionar usuário", [u[0] for u in users], key=f"pick_user_{role}_{user}")
    row = fetch_one("SELECT role, COALESCE(permissions,'') FROM users WHERE username = ?", (pick,))
    current_role = row[0] if row else "operador"
    current_perms = parse_perms(row[1] if row else "")

    new_role = st.selectbox(
        "Perfil (role)",
        ["admin", "diretor", "supervisora", "operador", "juridico"],
        index=["admin","diretor","supervisora","operador","juridico"].index(current_role) if current_role in ["admin","diretor","supervisora","operador","juridico"] else 3,
        key=f"new_role_{role}_{user}"
    )
    chosen = st.multiselect("Permissões extras (além do role)", ALL_PERMS, default=sorted(list(current_perms)), key=f"perm_multi_{role}_{user}")

    if st.button("Salvar role/permissões", key=f"btn_save_role_perm_{role}_{user}"):
        perm_str = ",".join(sorted(set(chosen)))
        execute("UPDATE users SET role = ?, permissions = ? WHERE username = ?", (new_role, perm_str, pick))
        audit_log("user_role_permissions_update", user, entity="user", entity_id=pick, details={"role": new_role, "permissions": perm_str})
        st.success("Atualizado ✅")
        st.rerun()

    st.divider()
    st.markdown("### 🔁 Resetar Senha")

    nova_senha = st.text_input("Nova senha temporária", type="password", key=f"reset_new_pw_{role}_{user}")
    if st.button("Resetar senha", key=f"btn_reset_user_{role}_{user}"):
        if not nova_senha or len(nova_senha) < 6:
            st.error("A senha precisa ter pelo menos 6 caracteres.")
        else:
            execute(
                "UPDATE users SET password_hash = ?, must_change_pw = 1 WHERE username = ?",
                (hash_pw(nova_senha), pick)
            )
            audit_log("user_password_reset", user, entity="user", entity_id=pick)
            st.success("Senha redefinida ✅ (troca obrigatória no próximo login)")
            st.rerun()

    st.divider()
    st.markdown("### ➕ Criar Novo Usuário")

    new_user = st.text_input("Usuário (login)", key=f"new_user_login_{role}_{user}").strip()
    new_name = st.text_input("Nome exibido", key=f"new_user_name_{role}_{user}").strip()
    new_role2 = st.selectbox("Perfil", ["operador", "juridico", "supervisora", "diretor"], key=f"new_user_role_{role}_{user}")
    new_pw = st.text_input("Senha inicial", type="password", key=f"new_user_pw_{role}_{user}")
    new_perm = st.multiselect("Permissões extras (opcional)", ALL_PERMS, default=[], key=f"new_user_perm_{role}_{user}")

    if st.button("Criar usuário", key=f"btn_create_user_{role}_{user}"):
        if not new_user or not new_name or not new_pw:
            st.error("Preencha todos os campos.")
        elif len(new_pw) < 6:
            st.error("A senha precisa ter pelo menos 6 caracteres.")
        else:
            try:
                execute("""
                    INSERT INTO users (username, display_name, role, password_hash, must_change_pw, permissions, created_at)
                    VALUES (?, ?, ?, ?, 1, ?, ?)
                """, (new_user, new_name, new_role2, hash_pw(new_pw), ",".join(sorted(set(new_perm))), now_iso()))
                audit_log("user_create", user, entity="user", entity_id=new_user, details={"role": new_role2})
                st.success("Usuário criado ✅ (troca obrigatória no 1º acesso)")
                st.rerun()
            except Exception:
                st.error("Usuário já existe (ou erro ao criar).")

def render_auditoria(role: str, user: str):
    if not has_perm(role, user, "view_audit"):
        st.info("Sem permissão para auditoria.")
        return

    st.markdown("### 🧾 Auditoria (log do sistema)")

    c1, c2, c3 = st.columns(3)
    with c1:
        f_actor = st.text_input("Filtrar por usuário (actor)", key=f"a_actor_{role}_{user}").strip()
    with c2:
        f_action = st.text_input("Filtrar por ação", key=f"a_action_{role}_{user}").strip()
    with c3:
        lim = st.number_input("Limite", min_value=50, max_value=2000, value=300, step=50, key=f"a_lim_{role}_{user}")

    where = []
    params = []

    if f_actor:
        where.append("LOWER(actor) LIKE ?")
        params.append(f"%{f_actor.lower()}%")
    if f_action:
        where.append("LOWER(action) LIKE ?")
        params.append(f"%{f_action.lower()}%")

    where_sql = ""
    if where:
        where_sql = "WHERE " + " AND ".join(where)

    dfa = df_audit(f"{where_sql} ORDER BY id DESC LIMIT ?", tuple(params + [int(lim)]))
    if dfa.empty:
        st.info("Sem logs com esse filtro.")
        return

    def _try_json(x):
        try:
            if not x:
                return ""
            obj = json.loads(x)
            return json.dumps(obj, ensure_ascii=False)
        except Exception:
            return str(x or "")

    dfa["details"] = dfa["details"].apply(_try_json)
    st.dataframe(dfa, use_container_width=True)

# =========================
# DASHBOARD VISUAL
# =========================
def render_dashboard(role: str, user: str, modo: str):
    if not has_perm(role, user, "view_dashboard"):
        st.info("Sem permissão para ver dashboard.")
        return

    k = kpis_global()
    mk = month_key()
    goal = get_goal(mk)

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("💰 Inadimplência (Saldo)", fmt_money(k["inad"]))
    c2.metric("💵 Recuperado (Total)", fmt_money(k["rec_total"]))
    c3.metric("📈 Recuperado (Mês)", fmt_money(k["rec_mes"]))
    c4.metric("🧾 Mensalidades (Mês)", f"{float(k['mens_mes']):.1f}")
    c5.metric("📅 Promessas em aberto", k["prom_abertas"])
    c6.metric("⚖️ Jurídico (Qtd)" if modo != "enxuto" else "⚖️ Jurídico (Saldo)", k["jur_count"] if modo != "enxuto" else fmt_money(k["jur_saldo"]))

    st.divider()
    st.markdown("### 🎯 Metas do mês")
    colg1, colg2 = st.columns(2)
    with colg1:
        st.metric("Meta (mensalidades)", int(goal["meta_mensalidades"]))
        if goal["meta_mensalidades"] > 0:
            st.progress(min(float(k["mens_mes"]) / float(goal["meta_mensalidades"]), 1.0))
    with colg2:
        st.metric("Meta (valor)", fmt_money(goal["meta_valor"]))
        if goal["meta_valor"] > 0:
            st.progress(min(float(k["rec_mes"]) / float(goal["meta_valor"]), 1.0))

    dfc = df_contracts()
    if dfc.empty:
        st.info("Ainda não há base importada.")
        return

    if modo == "enxuto":
        st.divider()
        dfc["risco"] = dfc["saldo"].apply(calc_risco)
        st.subheader("🚨 Top 30 maiores saldos")
        top = dfc.sort_values("saldo", ascending=False).head(30)
        view = top[["contract_id", "saldo", "status", "assigned_to", "risco", "is_legal", "legal_sent_date"]].copy()
        view["saldo"] = view["saldo"].apply(fmt_money)
        st.dataframe(view, use_container_width=True)

        st.subheader("⚖️ Jurídico (resumo)")
        jur = dfc[dfc["is_legal"] == 1].copy()
        if jur.empty:
            st.info("Nenhum contrato no jurídico.")
        else:
            def _dias_no_jur(x):
                if not x:
                    return None
                dt = pd.to_datetime(x, errors="coerce")
                if pd.isna(dt):
                    return None
                return (date.today() - dt.date()).days

            jur["dias_no_juridico"] = jur["legal_sent_date"].apply(_dias_no_jur)
            jur["dias_restantes"] = jur["dias_no_juridico"].apply(lambda d: max(JURIDICO_PRAZO_DIAS - d, 0) if d is not None else None)
            jv = jur[["contract_id", "saldo", "status", "dias_restantes"]].sort_values("dias_restantes", ascending=True).head(80).copy()
            jv["saldo"] = jv["saldo"].apply(fmt_money)
            st.dataframe(jv, use_container_width=True)

    else:
        st.divider()
        st.markdown("### 📊 Distribuição por Faixa de Saldo (proxy)")
        aging = aging_buckets(dfc)
        st.bar_chart(aging)

        st.divider()
        st.markdown("### 🧨 Maiores prioridades (Top 50)")
        dfc["promessa_quebrada"] = 0
        dprom = df_promises("WHERE status = 'QUEBRADA'")
        if not dprom.empty:
            broken = set(dprom["contract_id"].astype(str))
            dfc.loc[dfc["contract_id"].astype(str).isin(broken), "promessa_quebrada"] = 1

        scores = []
        for _, r in dfc.iterrows():
            scores.append(compute_scores(float(r["saldo"]), float(r["total_paid"]), int(r["promessa_quebrada"])))
        sc = pd.DataFrame(scores)
        dfc2 = pd.concat([dfc.reset_index(drop=True), sc], axis=1)
        dfc2["risco"] = dfc2["saldo"].apply(calc_risco)

        fila = dfc2[dfc2["saldo"] > 0].sort_values("prioridade", ascending=False).head(50)

        view = fila[["contract_id", "saldo", "status", "assigned_to", "is_legal", "risco", "prioridade"]].copy()
        view["saldo"] = view["saldo"].apply(fmt_money)
        st.dataframe(view, use_container_width=True)

# =========================
# TELAS POR PERFIL
# =========================

# -------------------------
# ADMIN
# -------------------------
if ROLE == "admin":
    st.subheader("🛡️ Administração do Sistema (Acesso Total)")

    tabs = st.tabs(
        ["📌 Dashboard", "📥 Importações", "📂 Carteira", "⚖️ Jurídico", "📅 Promessas", "🗓️ Agenda", "🧾 Pagamentos", "🎯 Metas", "👥 Usuários & Permissões", "🧾 Auditoria"]
    )

    with tabs[0]:
        render_dashboard(ROLE, USER, modo="completo")
    with tabs[1]:
        render_importacoes(ROLE, USER)
    with tabs[2]:
        render_carteira(ROLE, USER)
    with tabs[3]:
        render_juridico_visao(ROLE, USER)
    with tabs[4]:
        render_promessas(ROLE, USER)
    with tabs[5]:
        agenda_ui(ROLE, USER)
    with tabs[6]:
        payments_manage_ui(ROLE, USER, only_juridico=False)
    with tabs[7]:
        render_metas(ROLE, USER)
    with tabs[8]:
        render_usuarios_e_permissoes(ROLE, USER)
    with tabs[9]:
        render_auditoria(ROLE, USER)

    st.stop()

# -------------------------
# DIRETOR (RAFAEL)
# -------------------------
if ROLE == "diretor":
    render_dashboard(ROLE, USER, modo="enxuto")
    st.stop()

# -------------------------
# SUPERVISORA (FABIANA)
# -------------------------
if ROLE == "supervisora":
    st.subheader("🧭 Painel Completo - Supervisão (Fabiana)")

    tabs = st.tabs(
        ["📌 Dashboard", "📥 Importações", "📂 Carteira", "⚖️ Jurídico", "📅 Promessas", "🗓️ Agenda", "🧾 Pagamentos", "🎯 Metas", "👥 Usuários", "🧾 Auditoria"]
    )

    with tabs[0]:
        render_dashboard(ROLE, USER, modo="completo")
    with tabs[1]:
        render_importacoes(ROLE, USER)
    with tabs[2]:
        render_carteira(ROLE, USER)
    with tabs[3]:
        render_juridico_visao(ROLE, USER)
    with tabs[4]:
        render_promessas(ROLE, USER)
    with tabs[5]:
        agenda_ui(ROLE, USER)
    with tabs[6]:
        payments_manage_ui(ROLE, USER, only_juridico=False)
    with tabs[7]:
        render_metas(ROLE, USER)
    with tabs[8]:
        render_usuarios_e_permissoes(ROLE, USER)
    with tabs[9]:
        render_auditoria(ROLE, USER)

    st.stop()

# -------------------------
# OPERADORA (ELISA)
# -------------------------
if ROLE == "operador" and USER == "elisa":
    st.subheader("🎯 Operação - Elisa (Saldo ≥ R$400,00)")

    aba_carteira, aba_agenda_tab = st.tabs(["📂 Minha Carteira", "🗓️ Minha Agenda"])

    with aba_carteira:
        if not has_perm(ROLE, USER, "manage_portfolio"):
            st.info("Sem permissão para acessar carteira.")
            st.stop()

        dfc = df_contracts("WHERE is_legal = 0 AND assigned_to = 'elisa' AND status NOT IN ('QUITADO','CANCELADO')")
        if dfc.empty:
            st.info("Nenhum contrato na sua carteira no momento.")
            st.stop()

        dfc["promessa_quebrada"] = 0
        dprom = df_promises("WHERE status = 'QUEBRADA'")
        if not dprom.empty:
            broken = set(dprom["contract_id"].astype(str))
            dfc.loc[dfc["contract_id"].astype(str).isin(broken), "promessa_quebrada"] = 1

        scores = []
        for _, r in dfc.iterrows():
            scores.append(compute_scores(float(r["saldo"]), float(r["total_paid"]), int(r["promessa_quebrada"])))
        sc = pd.DataFrame(scores)
        dfc2 = pd.concat([dfc.reset_index(drop=True), sc], axis=1)
        dfc2["risco"] = dfc2["saldo"].apply(calc_risco)

        fila = dfc2.sort_values("prioridade", ascending=False)
        c1, c2, c3 = st.columns(3)
        c1.metric("Contratos ativos", int(len(fila)))
        c2.metric("Saldo da carteira", fmt_money(float(fila["saldo"].sum())))
        c3.metric("Promessas quebradas", int(fila["promessa_quebrada"].sum()))

        view = fila[["contract_id", "saldo", "status", "risco", "prioridade", "next_action_date"]].copy()
        view["saldo"] = view["saldo"].apply(fmt_money)
        st.dataframe(view, use_container_width=True)

        st.divider()
        st.markdown("### 🔎 Abrir contrato para atendimento")
        cid = st.text_input("Contrato", key="elisa_open").strip()
        if cid:
            row = fetch_one("""
                SELECT contract_id, email,
                       base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
                       status, assigned_to, is_legal, legal_sent_date
                FROM contracts WHERE contract_id = ?
            """, (cid,))
            if not row:
                st.error("Contrato não encontrado.")
            else:
                keys = ["contract_id", "email", "base_total", "qtd_mensalidades", "legal_fee", "total_effective", "total_paid", "saldo", "status", "assigned_to", "is_legal", "legal_sent_date"]
                rec = dict(zip(keys, row))
                contract_actions_panel(rec, can_manage_legal=False)

                st.markdown("#### 🧾 Últimos atendimentos")
                hist = df_interactions("WHERE contract_id = ? ORDER BY datetime(contact_date) DESC LIMIT 20", (cid,))
                if hist.empty:
                    st.info("Sem histórico ainda.")
                else:
                    st.dataframe(hist, use_container_width=True)

    with aba_agenda_tab:
        agenda_ui(ROLE, USER)

    st.stop()

# -------------------------
# JURÍDICO (JÉSSICA)
# -------------------------
if ROLE == "juridico" and USER == "jessica":
    st.subheader("⚖️ Jurídico - Jéssica (carteira mista + comissão)")

    aba_geral, aba_juridico_tab, aba_comissao, aba_import_tab, aba_agenda_tab, aba_pag, aba_audit = st.tabs(
        ["📂 Carteira Geral", "⚖️ Carteira Jurídico", "💸 Comissão", "📥 Import Jurídico", "🗓️ Agenda", "🧾 Pagamentos (Jurídico)", "🧾 Auditoria"]
    )

    with aba_geral:
        if not has_perm(ROLE, USER, "manage_portfolio"):
            st.info("Sem permissão para carteira.")
        else:
            st.markdown("### 📂 Demais devedores (não jurídico)")
            dfc = df_contracts("WHERE is_legal = 0 AND assigned_to = 'jessica' AND status NOT IN ('QUITADO','CANCELADO')")
            if dfc.empty:
                st.info("Nenhum contrato nessa carteira.")
            else:
                dfc["risco"] = dfc["saldo"].apply(calc_risco)
                view = dfc[["contract_id", "saldo", "status", "risco", "next_action_date"]].copy()
                view["saldo"] = view["saldo"].apply(fmt_money)
                st.dataframe(view.sort_values("saldo", ascending=False), use_container_width=True)

            st.divider()
            cid = st.text_input("Abrir contrato (geral)", key="jessica_open_geral").strip()
            if cid:
                row = fetch_one("""
                    SELECT contract_id, email,
                           base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
                           status, assigned_to, is_legal, legal_sent_date
                    FROM contracts WHERE contract_id = ?
                """, (cid,))
                if not row:
                    st.error("Contrato não encontrado.")
                else:
                    keys = ["contract_id", "email", "base_total", "qtd_mensalidades", "legal_fee", "total_effective", "total_paid", "saldo", "status", "assigned_to", "is_legal", "legal_sent_date"]
                    rec = dict(zip(keys, row))
                    contract_actions_panel(rec, can_manage_legal=False)

                    hist = df_interactions("WHERE contract_id = ? ORDER BY datetime(contact_date) DESC LIMIT 20", (cid,))
                    if hist.empty:
                        st.info("Sem histórico ainda.")
                    else:
                        st.dataframe(hist, use_container_width=True)

    with aba_juridico_tab:
        if not has_perm(ROLE, USER, "manage_portfolio"):
            st.info("Sem permissão para carteira.")
        else:
            st.markdown("### ⚖️ Contratos Jurídicos (taxa + prazo 60 dias)")
            dfj = df_contracts("WHERE is_legal = 1 AND assigned_to = 'jessica' AND status NOT IN ('QUITADO','CANCELADO')")
            if dfj.empty:
                st.info("Nenhum contrato jurídico atribuído.")
            else:
                def _dias_no_jur(x):
                    if not x:
                        return None
                    dt = pd.to_datetime(x, errors="coerce")
                    if pd.isna(dt):
                        return None
                    return (date.today() - dt.date()).days

                dfj["dias_no_juridico"] = dfj["legal_sent_date"].apply(_dias_no_jur)
                dfj["dias_restantes"] = dfj["dias_no_juridico"].apply(lambda d: max(JURIDICO_PRAZO_DIAS - d, 0) if d is not None else None)
                dfj["urgente"] = dfj["dias_restantes"].apply(lambda x: 1 if (x is not None and x <= 7) else 0)
                dfj["risco"] = dfj["saldo"].apply(calc_risco)

                c1, c2, c3 = st.columns(3)
                c1.metric("Qtd jurídico", int(len(dfj)))
                c2.metric("Saldo jurídico", fmt_money(float(dfj["saldo"].sum())))
                c3.metric("Urgentes (<=7 dias)", int(dfj["urgente"].sum()))

                view = dfj[["contract_id", "saldo", "status", "dias_restantes", "risco", "next_action_date"]].copy()
                view["saldo"] = view["saldo"].apply(fmt_money)
                st.dataframe(view.sort_values("dias_restantes", ascending=True), use_container_width=True)

            st.divider()
            cid = st.text_input("Abrir contrato (jurídico)", key="jessica_open_jur").strip()
            if cid:
                row = fetch_one("""
                    SELECT contract_id, email,
                           base_total, qtd_mensalidades, legal_fee, total_effective, total_paid, saldo,
                           status, assigned_to, is_legal, legal_sent_date
                    FROM contracts WHERE contract_id = ?
                """, (cid,))
                if not row:
                    st.error("Contrato não encontrado.")
                else:
                    keys = ["contract_id", "email", "base_total", "qtd_mensalidades", "legal_fee", "total_effective", "total_paid", "saldo", "status", "assigned_to", "is_legal", "legal_sent_date"]
                    rec = dict(zip(keys, row))
                    contract_actions_panel(rec, can_manage_legal=False)

                    hist = df_interactions("WHERE contract_id = ? ORDER BY datetime(contact_date) DESC LIMIT 20", (cid,))
                    if hist.empty:
                        st.info("Sem histórico ainda.")
                    else:
                        st.dataframe(hist, use_container_width=True)

    with aba_comissao:
        if not has_perm(ROLE, USER, "view_commission"):
            st.info("Sem permissão para ver comissão.")
        else:
            st.markdown("### 💸 Comissão (6% sobre recebidos do Jurídico)")
            col1, col2 = st.columns(2)
            with col1:
                d1 = st.date_input("Data inicial", value=date.today().replace(day=1), key="com_d1")
            with col2:
                d2 = st.date_input("Data final", value=date.today(), key="com_d2")

            pays_j = fetch_all("""
                SELECT p.payment_date, p.amount, p.payment_type, p.contract_id
                  FROM payments p
                  JOIN contracts c ON c.contract_id = p.contract_id
                 WHERE c.is_legal = 1
                   AND c.assigned_to = 'jessica'
                   AND date(p.payment_date) BETWEEN date(?) AND date(?)
                 ORDER BY date(p.payment_date) DESC
            """, (d1.isoformat(), d2.isoformat()))

            if not pays_j:
                st.info("Sem recebimentos do jurídico no período.")
            else:
                dfp = pd.DataFrame(pays_j, columns=["data", "valor", "tipo", "contrato"])
                total = float(dfp["valor"].sum())
                st.metric("Recebido (Jurídico)", fmt_money(total))
                st.metric("Comissão (6%)", fmt_money(total * COMISSAO_JESSICA))
                dfp["valor"] = dfp["valor"].apply(fmt_money)
                st.dataframe(dfp, use_container_width=True)

    with aba_import_tab:
        if not has_perm(ROLE, USER, "import_data"):
            st.info("Sem permissão para importar.")
        else:
            st.markdown("### 📥 Importar carteira do Jurídico (somente Jéssica)")
            up = st.file_uploader("Planilha jurídico (CSV/XLSX)", type=["csv", "xlsx"], key="up_jessica_jur")
            if up is not None:
                df_raw = read_uploaded_file(up)
                df_ok = validate_legal_df(df_raw)

                st.write("Prévia:")
                prev = df_ok.copy()
                prev["base_total"] = prev["base_total"].apply(fmt_money)
                st.dataframe(prev.head(120), use_container_width=True)

                if st.button("Confirmar import jurídico (Jéssica)", key="btn_imp_jessica"):
                    upsert_legal_contracts(df_ok, actor=USER)
                    st.cache_data.clear()
                    st.success(f"✅ Jurídico importado: {len(df_ok)} contratos.")
                    st.rerun()

    with aba_agenda_tab:
        agenda_ui(ROLE, USER)

    with aba_pag:
        payments_manage_ui(ROLE, USER, only_juridico=True)

    with aba_audit:
        render_auditoria(ROLE, USER)

    st.stop()

# -------------------------
# FALLBACK
# -------------------------
st.info("Seu perfil está ativo, mas não há uma tela específica configurada para este usuário.")
st.write("Use os padrões: admin / rafael / fabiana / elisa / jessica.")