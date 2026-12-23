import re
import sqlite3
import unicodedata
from pathlib import Path

DB_PATH = Path("data/arquivo_passivo.db")


def get_conn() -> sqlite3.Connection:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=10)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA foreign_keys=ON;")
    return conn


def _garantir_colunas_legado(conn: sqlite3.Connection) -> None:
    cols = {
        row[1]
        for row in conn.execute("PRAGMA table_info(alunos_arquivo)").fetchall()
    }
    if "pasta_sufixo" not in cols:
        conn.execute(
            "ALTER TABLE alunos_arquivo ADD COLUMN pasta_sufixo TEXT NOT NULL DEFAULT ''"
        )
    if "codigo_pasta_legado" not in cols:
        conn.execute(
            "ALTER TABLE alunos_arquivo ADD COLUMN codigo_pasta_legado TEXT"
        )
    # Garante unicidade considerando sufixo (ex.: 192 vs 192A)
    conn.execute(
        """
        CREATE UNIQUE INDEX IF NOT EXISTS uq_pasta_letra_numero_sufixo
        ON alunos_arquivo (pasta_letra, pasta_numero, pasta_sufixo)
        """
    )


def init_db() -> None:
    with get_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS alunos_arquivo (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nome_completo TEXT NOT NULL,
                nome_mae TEXT,
                data_nascimento TEXT,
                pasta_letra TEXT NOT NULL,
                pasta_numero INTEGER NOT NULL,
                pasta_sufixo TEXT NOT NULL DEFAULT '',
                codigo_pasta_legado TEXT,
                ano_movimentacao INTEGER,
                situacao TEXT CHECK(situacao IN ('TRANSFERIDO', 'CONCLUIDO', 'OUTRO')),
                observacoes TEXT,
                atualizado_em TEXT DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(pasta_letra, pasta_numero, pasta_sufixo)
            );
            """
        )
        _garantir_colunas_legado(conn)

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS exclusoes_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                aluno_id_antigo INTEGER,
                nome_completo TEXT,
                pasta_letra TEXT,
                pasta_numero INTEGER,
                motivo TEXT,
                excluido_em TEXT DEFAULT CURRENT_TIMESTAMP
            );
            """
        )

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS conflitos_migracao (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                pasta_letra TEXT NOT NULL,
                pasta_numero INTEGER NOT NULL,
                nome_atual TEXT,
                nasc_atual TEXT,
                nome_novo TEXT,
                nasc_novo TEXT,
                arquivo_origem TEXT,
                aba_origem TEXT,
                status TEXT DEFAULT 'PENDENTE' CHECK(status IN ('PENDENTE', 'MANTIDO', 'SUBSTITUIDO')),
                criado_em TEXT DEFAULT CURRENT_TIMESTAMP,
                resolvido_em TEXT
            );
            """
        )



def extrair_primeira_letra(nome: str) -> str | None:
    if not nome:
        return None
    limpo = nome.strip()
    sem_acento = "".join(
        ch for ch in unicodedata.normalize("NFD", limpo)
        if unicodedata.category(ch) != "Mn"
    )
    match = re.search(r"[A-Za-z]", sem_acento)
    return match.group(0).upper() if match else None


def proximo_numero_letra(letra: str) -> int:
    if not letra:
        return 1
    with get_conn() as conn:
        cur = conn.execute(
            """
            SELECT COALESCE(MAX(CAST(pasta_numero AS INTEGER)), 0) + 1
            FROM alunos_arquivo
            WHERE pasta_letra = ?
            """,
            (letra.upper(),),
        )
        return int(cur.fetchone()[0])


def buscar_aluno_por_id(aluno_id: int) -> dict | None:
    with get_conn() as conn:
        conn.row_factory = sqlite3.Row
        row = conn.execute(
            "SELECT * FROM alunos_arquivo WHERE id = ?",
            (aluno_id,),
        ).fetchone()
        return dict(row) if row else None


def atualizar_aluno(
    aluno_id: int,
    nome_completo: str,
    nome_mae: str | None,
    data_nascimento: str | None,
    ano_movimentacao: int | None,
    situacao: str,
    observacoes: str | None,
) -> None:
    with get_conn() as conn:
        conn.execute(
            """
            UPDATE alunos_arquivo
            SET nome_completo = ?,
                nome_mae = ?,
                data_nascimento = ?,
                ano_movimentacao = ?,
                situacao = ?,
                observacoes = ?,
                atualizado_em = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (
                nome_completo.strip().upper(),
                nome_mae.strip().upper() if nome_mae else None,
                data_nascimento.strip() if data_nascimento else None,
                int(ano_movimentacao) if ano_movimentacao is not None else None,
                situacao,
                observacoes.strip() if observacoes else None,
                aluno_id,
            ),
        )


def excluir_aluno(aluno_id: int, motivo: str | None = None) -> dict | None:
    registro = buscar_aluno_por_id(aluno_id)
    if not registro:
        return None

    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO exclusoes_log (
                aluno_id_antigo, nome_completo, pasta_letra, pasta_numero, motivo
            ) VALUES (?, ?, ?, ?, ?)
            """,
            (
                registro["id"],
                registro["nome_completo"],
                registro["pasta_letra"],
                registro["pasta_numero"],
                motivo.strip() if motivo else None,
            ),
        )
        conn.execute("DELETE FROM alunos_arquivo WHERE id = ?", (aluno_id,))

    return registro


def listar_conflitos_pendentes() -> list[dict]:
    with get_conn() as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute(
            """
            SELECT *
            FROM conflitos_migracao
            WHERE status = 'PENDENTE'
            ORDER BY pasta_letra ASC, pasta_numero ASC, id ASC
            """
        ).fetchall()
        return [dict(r) for r in rows]


def resolver_conflito_manter_atual(conflito_id: int) -> None:
    with get_conn() as conn:
        conn.execute(
            """
            UPDATE conflitos_migracao
            SET status = 'MANTIDO',
                resolvido_em = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (conflito_id,),
        )


def resolver_conflito_substituir(conflito_id: int) -> bool:
    with get_conn() as conn:
        conn.row_factory = sqlite3.Row
        conflito = conn.execute(
            "SELECT * FROM conflitos_migracao WHERE id = ? AND status = 'PENDENTE'",
            (conflito_id,),
        ).fetchone()
        if not conflito:
            return False

        obs_conflito = (
            f"Conflito resolvido ({conflito['arquivo_origem']} [{conflito['aba_origem']}]); "
            f"anterior: {conflito['nome_atual'] or '-'}"
        )

        conn.execute(
            """
            UPDATE alunos_arquivo
            SET nome_completo = ?,
                data_nascimento = COALESCE(?, data_nascimento),
                observacoes = CASE
                    WHEN observacoes IS NULL OR observacoes = '' THEN ?
                    ELSE observacoes || ' | ' || ?
                END,
                atualizado_em = CURRENT_TIMESTAMP
            WHERE pasta_letra = ? AND pasta_numero = ?
            """,
            (
                conflito["nome_novo"],
                conflito["nasc_novo"],
                obs_conflito,
                obs_conflito,
                conflito["pasta_letra"],
                conflito["pasta_numero"],
            ),
        )

        conn.execute(
            """
            UPDATE conflitos_migracao
            SET status = 'SUBSTITUIDO',
                resolvido_em = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (conflito_id,),
        )
    return True
