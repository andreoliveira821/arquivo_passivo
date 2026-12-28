import streamlit as st
from database import (
    init_db,
    get_conn,
    extrair_primeira_letra,
    proximo_numero_letra,
    buscar_aluno_por_id,
    atualizar_aluno,
    excluir_aluno,
)

from exportar_excel import carregar_dataframe, salvar_backup_excel, gerar_csv_bytes

st.set_page_config(page_title="Arquivo Passivo", layout="wide")
init_db()

st.title("Arquivo Passivo Escolar")

aba_consulta, aba_cadastro, aba_exportar, aba_editar = st.tabs(
    ["Consultar", "Novo registro", "Exportar / Backup", "Editar Registros"]
)

with aba_consulta:
    termo = st.text_input(
        "Pesquisar por nome do aluno, nome da mãe ou data de nascimento (ex.: 15/03/2008)"
    ).strip()

    df = carregar_dataframe()

    if not df.empty:
        # Coluna visual para facilitar a ida à pasta física
        df.insert(
            0,
            "Pasta / Nº",
            df["pasta_letra"].fillna("") + " - " + df["pasta_numero"].astype(str),
        )

        if termo:
            mask = (
                df["nome_completo"].fillna("").str.contains(termo, case=False, na=False)
                | df["nome_mae"].fillna("").str.contains(termo, case=False, na=False)
                | df["data_nascimento"].fillna("").str.contains(termo, case=False, na=False)
            )
            df = df[mask]

        st.caption(f"{len(df)} registro(s) encontrado(s)")
        st.dataframe(
            df.drop(columns=["id"], errors="ignore"),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("Nenhum registro cadastrado ainda.")

with aba_cadastro:
    st.caption("Digite o nome completo e pressione Enter para calcular a letra e o próximo número.")

    nome_completo = st.text_input("Nome completo *", key="cad_nome")
    letra_auto = extrair_primeira_letra(nome_completo) if nome_completo.strip() else ""
    numero_auto = proximo_numero_letra(letra_auto) if letra_auto else 1

    col_loc1, col_loc2 = st.columns(2)
    with col_loc1:
        pasta_letra = st.text_input(
            "Letra da pasta",
            value=letra_auto,
            disabled=True,  # evita alteração acidental
        )
    with col_loc2:
        pasta_numero = st.number_input(
            "Nº sequencial da letra",
            min_value=1,
            value=int(numero_auto),
            step=1,
            disabled=True,
        )

    col1, col2 = st.columns(2)
    with col1:
        nome_mae = st.text_input("Nome da mãe")
        data_nascimento = st.text_input("Data de nascimento (DD/MM/AAAA)")
    with col2:
        situacao = st.selectbox("Situação", ["TRANSFERIDO", "CONCLUIDO", "OUTRO"])
        ano_movimentacao = st.number_input(
            "Ano de conclusão / transferência",
            min_value=1950,
            max_value=2100,
            value=2026,
            step=1,
        )

    observacoes = st.text_area("Observações")

    if st.button("Salvar registro", type="primary"):
        if not nome_completo.strip():
            st.error("Informe o nome completo do aluno.")
        else:
            letra_final = extrair_primeira_letra(nome_completo)
            numero_final = proximo_numero_letra(letra_final)
            with get_conn() as conn:
                conn.execute(
                    """
                    INSERT INTO alunos_arquivo (
                        nome_completo, nome_mae, data_nascimento,
                        pasta_letra, pasta_numero, ano_movimentacao,
                        situacao, observacoes
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        nome_completo.strip().upper(),
                        nome_mae.strip().upper() or None,
                        data_nascimento.strip() or None,
                        letra_final,
                        numero_final,
                        int(ano_movimentacao),
                        situacao,
                        observacoes.strip() or None,
                    ),
                )
            st.success(f"Registro salvo na pasta **{letra_final} - Nº {numero_final}**.")

with aba_exportar:
    st.write("Gere uma cópia fora do sistema para manter o histórico acessível no Excel.")
    if st.button("Salvar cópia .xlsx em backups/"):
        caminho = salvar_backup_excel()
        st.success(f"Backup guardado em: {caminho}")

    st.download_button(
        label="Baixar CSV (compatível com Excel)",
        data=gerar_csv_bytes(),
        file_name="arquivo_passivo.csv",
        mime="text/csv",
    )

with aba_editar:
    df_ed = carregar_dataframe()
    if df_ed.empty:
        st.info("Não há registros para editar ou excluir.")
    else:
        opcoes = {
            f"{row['pasta_letra']}-{row['pasta_numero']} | {row['nome_completo']}": int(row["id"])
            for _, row in df_ed.iterrows()
        }
        rotulo_escolhido = st.selectbox("Selecione o registro", list(opcoes.keys()))
        aluno_id = opcoes[rotulo_escolhido]
        dados = buscar_aluno_por_id(aluno_id)

        st.caption(
            f"Localização física preservada: **{dados['pasta_letra']} - Nº {dados['pasta_numero']}** "
            "(não muda ao editar nem ao excluir outros alunos)."
        )

        with st.form(f"form_editar_{aluno_id}"):
            ed_nome = st.text_input("Nome completo *", value=dados["nome_completo"] or "")
            col1, col2 = st.columns(2)
            with col1:
                ed_mae = st.text_input("Nome da mãe", value=dados["nome_mae"] or "")
                ed_nasc = st.text_input(
                    "Data de nascimento (DD/MM/AAAA)",
                    value=dados["data_nascimento"] or "",
                )
            with col2:
                situacoes = ["TRANSFERIDO", "CONCLUIDO", "OUTRO"]
                idx_sit = situacoes.index(dados["situacao"]) if dados["situacao"] in situacoes else 0
                ed_sit = st.selectbox("Situação", situacoes, index=idx_sit)
                ed_ano = st.number_input(
                    "Ano de conclusão / transferência",
                    min_value=1950,
                    max_value=2100,
                    value=int(dados["ano_movimentacao"] or 2026),
                    step=1,
                )
            ed_obs = st.text_area("Observações", value=dados["observacoes"] or "")
            salvar_ed = st.form_submit_button("Salvar alterações", type="primary")

        if salvar_ed:
            if not ed_nome.strip():
                st.error("O nome completo não pode ficar vazio.")
            else:
                atualizar_aluno(
                    aluno_id=aluno_id,
                    nome_completo=ed_nome,
                    nome_mae=ed_mae,
                    data_nascimento=ed_nasc,
                    ano_movimentacao=int(ed_ano),
                    situacao=ed_sit,
                    observacoes=ed_obs,
                )
                st.success("Registro atualizado sem alterar a numeração da pasta.")
                st.rerun()

        st.divider()
        st.markdown("#### Excluir registro")
        motivo_exc = st.text_input("Motivo da exclusão (opcional)", key=f"mot_{aluno_id}")
        confirmar_exc = st.checkbox("Confirmo que desejo excluir este registro", key=f"conf_{aluno_id}")

        if st.button("Excluir permanentemente", disabled=not confirmar_exc, key=f"btn_exc_{aluno_id}"):
            removido = excluir_aluno(aluno_id, motivo=motivo_exc)
            if removido:
                st.warning(
                    f"Removido **{removido['nome_completo']}** "
                    f"({removido['pasta_letra']}-{removido['pasta_numero']}). "
                    "Os demais números continuam iguais."
                )
                st.rerun()
