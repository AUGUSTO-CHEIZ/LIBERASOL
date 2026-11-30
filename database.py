import sqlite3
import hashlib
import os
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "storage", "sistema.db")


def get_conn():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def hash_senha(senha: str) -> str:
    return hashlib.sha256(senha.encode("utf-8")).hexdigest()


def verificar_senha(senha: str, senha_hash: str) -> bool:
    return hash_senha(senha) == senha_hash


def _garantir_colunas(conn):
    cols_users = {r["name"] for r in conn.execute("PRAGMA table_info(usuarios)").fetchall()}
    if "multi_tecnico" not in cols_users:
        conn.execute("ALTER TABLE usuarios ADD COLUMN multi_tecnico INTEGER NOT NULL DEFAULT 1")
    if "perfis_json" not in cols_users:
        conn.execute("ALTER TABLE usuarios ADD COLUMN perfis_json TEXT NOT NULL DEFAULT '[]'")
    if "pode_kanban" not in cols_users:
        conn.execute("ALTER TABLE usuarios ADD COLUMN pode_kanban INTEGER NOT NULL DEFAULT 0")

    cols_proj = {r["name"] for r in conn.execute("PRAGMA table_info(projetos)").fetchall()}
    if "codigo" not in cols_proj:
        conn.execute("ALTER TABLE projetos ADD COLUMN codigo TEXT DEFAULT ''")
    if "status" not in cols_proj:
        conn.execute("ALTER TABLE projetos ADD COLUMN status TEXT DEFAULT 'documentacao_feita'")


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome_acesso TEXT NOT NULL,
            email TEXT NOT NULL UNIQUE,
            senha_hash TEXT NOT NULL,
            is_admin INTEGER NOT NULL DEFAULT 0,
            ativo INTEGER NOT NULL DEFAULT 1,
            limite_mensal INTEGER NOT NULL DEFAULT 10,
            multi_tecnico INTEGER NOT NULL DEFAULT 1,
            pode_kanban INTEGER NOT NULL DEFAULT 0,
            tecnico_nome TEXT DEFAULT '',
            tecnico_registro TEXT DEFAULT '',
            assinatura_path TEXT DEFAULT '',
            perfis_json TEXT NOT NULL DEFAULT '[]',
            criado_em TEXT NOT NULL
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS projetos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            usuario_id INTEGER NOT NULL,
            codigo TEXT DEFAULT '',
            status TEXT DEFAULT 'documentacao_feita',
            concessionaria TEXT NOT NULL,
            modalidade TEXT NOT NULL,
            cliente_nome TEXT NOT NULL,
            cpf_cnpj TEXT DEFAULT '',
            uc TEXT DEFAULT '',
            endereco TEXT DEFAULT '',
            cidade TEXT DEFAULT '',
            potencia_kw TEXT DEFAULT '',
            padrao_ged13 TEXT DEFAULT '',
            dados_json TEXT NOT NULL,
            pasta_saida TEXT NOT NULL,
            arquivos_json TEXT NOT NULL,
            criado_em TEXT NOT NULL,
            FOREIGN KEY (usuario_id) REFERENCES usuarios(id)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS uso_mensal (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            usuario_id INTEGER NOT NULL,
            criado_em TEXT NOT NULL
        )
    """)

    _garantir_colunas(conn)

    # Migra histórico existente caso uso_mensal ainda esteja vazio
    qtd_uso = cur.execute("SELECT COUNT(*) AS total FROM uso_mensal").fetchone()["total"]
    if qtd_uso == 0:
        existentes = cur.execute("SELECT usuario_id, criado_em FROM projetos").fetchall()
        for row in existentes:
            cur.execute(
                "INSERT INTO uso_mensal (usuario_id, criado_em) VALUES (?, ?)",
                (row["usuario_id"], row["criado_em"]),
            )

    admin_email = os.environ.get("ADMIN_EMAIL", "admin@sistema.com").lower().strip()
    admin_senha = os.environ.get("ADMIN_SENHA", "admin123")
    admin_existe = cur.execute("SELECT id FROM usuarios WHERE email = ?", (admin_email,)).fetchone()
    if not admin_existe:
        cur.execute("""
            INSERT INTO usuarios (nome_acesso, email, senha_hash, is_admin, ativo, limite_mensal, multi_tecnico, pode_kanban, tecnico_nome, tecnico_registro, perfis_json, criado_em)
            VALUES (?, ?, ?, 1, 1, 999999, 3, 1, 'Augusto Cheiz', '04130415069', '[]', ?)
        """, ("Administrador", admin_email, hash_senha(admin_senha), datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    else:
        cur.execute("UPDATE usuarios SET pode_kanban = 1 WHERE is_admin = 1")

    conn.commit()
    conn.close()


def registrar_uso_projeto(usuario_id: int, criado_em: str | None = None):
    data_reg = criado_em or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_conn()
    conn.execute(
        "INSERT INTO uso_mensal (usuario_id, criado_em) VALUES (?, ?)",
        (usuario_id, data_reg),
    )
    conn.commit()
    conn.close()


def contar_projetos_mes_atual(usuario_id: int) -> int:
    prefixo_mes = datetime.now().strftime("%Y-%m")
    conn = get_conn()
    row = conn.execute(
        "SELECT COUNT(*) AS total FROM uso_mensal WHERE usuario_id = ? AND criado_em LIKE ?",
        (usuario_id, f"{prefixo_mes}%"),
    ).fetchone()
    conn.close()
    return int(row["total"]) if row else 0