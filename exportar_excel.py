from datetime import datetime
from pathlib import Path
import pandas as pd
from database import get_conn

BACKUP_DIR = Path("backups")

def carregar_dataframe() -> pd.DataFrame:
    query = """
        SELECT
            id,
            nome_completo,
            nome_mae,
            data_nascimento,
            pasta_letra,
            pasta_numero,
            ano_movimentacao,
            situacao,
            observacoes,
            atualizado_em
        FROM alunos_arquivo
        ORDER BY nome_completo COLLATE NOCASE ASC, id ASC
    """
    with get_conn() as conn:
        return pd.read_sql_query(query, conn)

def salvar_backup_excel() -> Path:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    df = carregar_dataframe()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = BACKUP_DIR / f"arquivo_passivo_{timestamp}.xlsx"
    with pd.ExcelWriter(destino, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Arquivo_Passivo", index=False)
    return destino

def gerar_csv_bytes() -> bytes:
    df = carregar_dataframe()
    return df.to_csv(index=False, sep=";").encode("utf-8-sig")
