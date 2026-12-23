import re
from pathlib import Path
import openpyxl
from database import (
    init_db,
    get_conn,
    extrair_primeira_letra,
    proximo_numero_letra,
)

LEGADOS_DIR = Path("data/legados")
IGNORAR_ABAS = {
    "RESUMO",
    "CONFIG",
    "MODELO",
    "INSTRUCOES",
    "INSTRUÇÕES",
    "INDICE",
    "ÍNDICE",
}


def extrair_letra_da_aba(titulo_aba: str) -> str | None:
    match = re.search(r"LETRA\s+([A-Z])", titulo_aba.strip().upper())
    return match.group(1) if match else None


def normalizar_texto(valor) -> str | None:
    if valor is None:
        return None
    texto = re.sub(r"\s+", " ", str(valor).strip()).upper()
    return texto or None


def normalizar_data(valor) -> str | None:
    if valor is None:
        return None
    if hasattr(valor, "strftime"):
        return valor.strftime("%d/%m/%Y")
    texto = str(valor).strip()
    return texto or None


def data_suspeita(data_str: str | None) -> bool:
    if not data_str:
        return False
    m = re.search(r"(\d{4})$", data_str.strip())
    if not m:
        return False
    ano = int(m.group(1))
    return ano < 1900 or ano > 2026


def parse_codigo_pasta(valor) -> tuple[int | None, str, str | None]:
    """
    Retorna (numero, sufixo, codigo_bruto).
    Exemplos:
      '192A'   -> (192, 'A', '192A')
      '1.349'  -> (1349, '', '1.349')
      '2..262' -> (2262, '', '2..262')
    """
    if valor is None:
        return None, "", None

    bruto = re.sub(r"\s+", "", str(valor).strip().upper())
    if not bruto:
        return None, "", None

    limpo = re.sub(r"\.+", ".", bruto)
    match = re.match(r"^(\d+)(?:[.,](\d+))?([A-Z]+)?$", limpo)
    if match:
        parte_int, parte_dec, sufixo = match.groups()
        sufixo = sufixo or ""
        if parte_dec:
            numero = (
                int(f"{parte_int}{parte_dec}")
                if len(parte_dec) == 3
                else int(parte_int)
            )
        else:
            numero = int(parte_int)

        codigo_legado = bruto if (sufixo or ".." in bruto) else None
        return (numero if numero > 0 else None), sufixo, codigo_legado

    digitos = re.findall(r"\d+", limpo)
    if digitos:
        return int("".join(digitos)), "", bruto
    return None, "", bruto


def construir_mapa_mesclas(ws) -> dict[tuple[int, int], tuple[int, int]]:
    """Mapeia qualquer (linha, coluna) dentro de uma mescla para sua origem (min_row, min_col)."""
    mapa = {}
    for rng in ws.merged_cells.ranges:
        origem = (rng.min_row, rng.min_col)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                mapa[(r, c)] = origem
    return mapa


def valor_celula(ws, mapa_mesclas: dict, linha: int, col: int):
    r, c = mapa_mesclas.get((linha, col), (linha, col))
    return ws.cell(row=r, column=c).value


def encontrar_colunas_cabecalho(ws, mapa_mesclas: dict) -> tuple[int, int, int, int | None]:
    """
    Detecta Nº, NOME (ex.: B:F) e D. NASC. (ex.: G:H) mesmo com cabeçalhos mesclados.
    """
    for row_idx in range(1, min(ws.max_row + 1, 15)):
        mapa_cols = {}
        for col_idx in range(1, ws.max_column + 1):
            val = valor_celula(ws, mapa_mesclas, row_idx, col_idx)
            if val is None:
                continue
            chave = re.sub(r"[^A-Z]", "", str(val).upper())
            if chave in {"N", "NO", "NUM", "NUMERO"} and "num" not in mapa_cols:
                mapa_cols["num"] = col_idx
            elif "NOME" in chave and "nome" not in mapa_cols:
                mapa_cols["nome"] = col_idx
            elif ("NASC" in chave or "DNASC" in chave) and "nasc" not in mapa_cols:
                mapa_cols["nasc"] = col_idx
        if "nome" in mapa_cols:
            return (
                row_idx,
                mapa_cols.get("num", 1),
                mapa_cols["nome"],
                mapa_cols.get("nasc"),
            )

    # Fallback para o layout padrão: A=Nº, B:F=NOME (col 2), G:H=D. NASC. (col 7)
    return 3, 1, 2, 7


def _conflito_pendente_existe(
    conn,
    letra: str,
    numero: int,
    nome_novo: str,
    arquivo_origem: str,
) -> bool:
    row = conn.execute(
        """
        SELECT 1
        FROM conflitos_migracao
        WHERE pasta_letra = ?
          AND pasta_numero = ?
          AND COALESCE(nome_novo, '') = ?
          AND COALESCE(arquivo_origem, '') = ?
          AND status = 'PENDENTE'
        LIMIT 1
        """,
        (letra, numero, nome_novo, arquivo_origem),
    ).fetchone()
    return row is not None


def migrar_xlsx(caminho: Path) -> dict:
    wb = openpyxl.load_workbook(caminho, data_only=True)
    resumo = {
        "arquivo": caminho.name,
        "abas_lidas": 0,
        "inseridos": 0,
        "iguais": 0,
        "conflitos": 0,
        "datas_suspeitas": 0,
        "sem_nome": 0,
    }

    with get_conn() as conn:
        for nome_aba in wb.sheetnames:
            if nome_aba.strip().upper() in IGNORAR_ABAS:
                continue

            ws = wb[nome_aba]
            if ws.sheet_state != "visible":
                continue

            resumo["abas_lidas"] += 1
            letra_aba = extrair_letra_da_aba(nome_aba)
            mapa_mesclas = construir_mapa_mesclas(ws)
            linha_cab, col_num, col_nome, col_nasc = encontrar_colunas_cabecalho(
                ws, mapa_mesclas
            )

            for row_idx in range(linha_cab + 1, ws.max_row + 1):
                nome_raw = valor_celula(ws, mapa_mesclas, row_idx, col_nome)
                nome_limpo = normalizar_texto(nome_raw)
                if not nome_limpo:
                    resumo["sem_nome"] += 1
                    continue

                letra_final = letra_aba or extrair_primeira_letra(nome_limpo)
                if not letra_final:
                    resumo["sem_nome"] += 1
                    continue

                num_raw = valor_celula(ws, mapa_mesclas, row_idx, col_num)
                numero_final, sufixo_final, codigo_legado = parse_codigo_pasta(num_raw)
                if numero_final is None:
                    numero_final = proximo_numero_letra(letra_final)

                nasc_raw = (
                    valor_celula(ws, mapa_mesclas, row_idx, col_nasc)
                    if col_nasc is not None
                    else None
                )
                data_nasc = normalizar_data(nasc_raw)

                obs_partes = [f"Migrado de {caminho.name} [{nome_aba}]"]
                if codigo_legado:
                    obs_partes.append(f"Cod. legado: {codigo_legado}")
                if data_suspeita(data_nasc):
                    resumo["datas_suspeitas"] += 1
                    obs_partes.append(f"Revisar data: {data_nasc}")
                observacao_final = " | ".join(obs_partes)

                existente = conn.execute(
                    """
                    SELECT id, nome_completo, data_nascimento
                    FROM alunos_arquivo
                    WHERE pasta_letra = ?
                      AND pasta_numero = ?
                      AND pasta_sufixo = ?
                    """,
                    (letra_final, numero_final, sufixo_final),
                ).fetchone()

                if existente is None:
                    conn.execute(
                        """
                        INSERT INTO alunos_arquivo (
                            nome_completo, nome_mae, data_nascimento,
                            pasta_letra, pasta_numero, pasta_sufixo,
                            codigo_pasta_legado, ano_movimentacao,
                            situacao, observacoes
                        ) VALUES (?, NULL, ?, ?, ?, ?, ?, NULL, 'OUTRO', ?)
                        """,
                        (
                            nome_limpo,
                            data_nasc,
                            letra_final,
                            numero_final,
                            sufixo_final,
                            codigo_legado,
                            observacao_final,
                        ),
                    )
                    resumo["inseridos"] += 1
                else:
                    _, nome_atual, nasc_atual = existente
                    mesmo_nome = (nome_atual or "").strip().upper() == nome_limpo
                    mesma_data = (nasc_atual or "").strip() == (data_nasc or "").strip()

                    if mesmo_nome and mesma_data:
                        resumo["iguais"] += 1
                    elif not _conflito_pendente_existe(
                        conn, letra_final, numero_final, nome_limpo, caminho.name
                    ):
                        rotulo_pasta = f"{letra_final}-{numero_final}{sufixo_final}"
                        conn.execute(
                            """
                            INSERT INTO conflitos_migracao (
                                pasta_letra, pasta_numero, nome_atual, nasc_atual,
                                nome_novo, nasc_novo, arquivo_origem, aba_origem
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                letra_final,
                                numero_final,
                                nome_atual,
                                nasc_atual,
                                nome_limpo,
                                data_nasc,
                                caminho.name,
                                f"{nome_aba} ({rotulo_pasta})",
                            ),
                        )
                        resumo["conflitos"] += 1

    wb.close()
    return resumo


def executar_migracao():
    init_db()
    LEGADOS_DIR.mkdir(parents=True, exist_ok=True)
    arquivos = sorted(LEGADOS_DIR.glob("*.xlsx"))

    if not arquivos:
        print(f"Nenhum arquivo .xlsx encontrado em {LEGADOS_DIR}.")
        return

    for arq in arquivos:
        res = migrar_xlsx(arq)
        print(
            f"{res['arquivo']} (abas: {res['abas_lidas']}) -> "
            f"inseridos: {res['inseridos']} | iguais: {res['iguais']} | "
            f"conflitos: {res['conflitos']} | datas_suspeitas: {res['datas_suspeitas']} | "
            f"vazias: {res['sem_nome']}"
        )


if __name__ == "__main__":
    executar_migracao()
