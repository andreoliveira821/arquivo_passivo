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

st.set_page_config(
    page_title="Arquivo Passivo",
    layout="wide",
    initial_sidebar_state="collapsed",
)
init_db()

# ---------------------------------------------------------------------------
# Visual
# Regras aplicadas: hierarquia (a pasta manda), grade de 8px,
# só 4 tamanhos de fonte (32 / 20 / 16 / 13), fundo sólido,
# sem degradê, sem emoji como ícone e sem card dentro de card.
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
    :root {
        --ap-accent: #1b6b4a;
        --ap-danger: #b42318;
        --ap-border: rgba(120, 130, 140, 0.35);
        --ap-surface: rgba(120, 130, 140, 0.08);
    }

    /* Largura de trabalho confortável, mesmo em monitor grande */
    .block-container {
        max-width: 1280px;
        padding: 32px 32px 64px;
    }

    /* Some com a cara de ferramenta genérica */
    #MainMenu, footer { visibility: hidden; }
    header[data-testid="stHeader"] { background: transparent; }
    [data-testid="stToolbar"], [data-testid="stDecoration"],
    [data-testid="stStatusWidget"] { display: none !important; }

    /* Escala de fonte: 32 / 20 / 16 / 13, nada fora disso */
    html, body, [class*="css"] { font-size: 16px; }
    h1 { font-size: 32px !important; line-height: 40px !important; letter-spacing: -0.02em; }
    h2, h3, h4 { font-size: 20px !important; line-height: 24px !important; }
    [data-testid="stCaptionContainer"], .stCaption { font-size: 13px !important; }
    label, [data-testid="stWidgetLabel"] p { font-size: 13px !important; }

    /* Cabeçalho */
    .ap-header {
        display: flex;
        justify-content: space-between;
        align-items: flex-end;
        gap: 16px;
        flex-wrap: wrap;
        margin-bottom: 24px;
    }
    .ap-header h1 { margin: 0; padding: 0; }
    .ap-subtitle { font-size: 13px; opacity: 0.7; margin-top: 8px; }
    .ap-count { text-align: right; }
    .ap-count strong {
        display: block;
        font-size: 32px;
        line-height: 32px;
        font-variant-numeric: tabular-nums;
    }
    .ap-count span { font-size: 13px; opacity: 0.7; }

    /* Abas: texto limpo, sublinhado na ativa, sem caixa */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        border-bottom: 1px solid var(--ap-border);
    }
    .stTabs [data-baseweb="tab"] {
        font-size: 16px;
        padding: 8px 16px 16px;
        background: transparent;
    }
    .stTabs [aria-selected="true"] { font-weight: 700; }
    .stTabs [data-baseweb="tab-highlight"] { background-color: var(--ap-accent); }
    .stTabs [data-baseweb="tab-panel"] { padding-top: 24px; }

    /* Campos: cantos discretos, altura na grade de 8, foco visível */
    .stTextInput input, .stNumberInput input, .stTextArea textarea,
    .stSelectbox [data-baseweb="select"] > div {
        border-radius: 8px !important;
        min-height: 48px;
        font-size: 16px;
    }
    .stTextInput input:focus, .stNumberInput input:focus,
    .stTextArea textarea:focus {
        border-color: var(--ap-accent) !important;
        box-shadow: 0 0 0 2px rgba(27, 107, 74, 0.25) !important;
    }

    /* Botões */
    .stButton button, .stDownloadButton button, .stFormSubmitButton button {
        border-radius: 8px;
        min-height: 48px;
        padding: 8px 24px;
        font-size: 16px;
        font-weight: 650;
    }
    .stButton button[kind="primary"],
    .stFormSubmitButton button[kind="primary"] {
        background-color: var(--ap-accent);
        border-color: var(--ap-accent);
        color: #ffffff;
    }
    .stButton button[kind="primary"]:hover,
    .stFormSubmitButton button[kind="primary"]:hover {
        background-color: #15573c;
        border-color: #15573c;
        color: #ffffff;
    }

    /* Tabela */
    [data-testid="stDataFrame"] {
        border: 1px solid var(--ap-border);
        border-radius: 8px;
        overflow: hidden;
    }

    /* Destaque da pasta: é o elemento principal da tela */
    .ap-pasta {
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 16px;
        flex-wrap: wrap;
        border: 1px solid var(--ap-border);
        border-left: 4px solid var(--ap-accent);
        border-radius: 8px;
        background: var(--ap-surface);
        padding: 16px 24px;
        margin: 16px 0 24px;
    }
    .ap-pasta span { font-size: 13px; opacity: 0.75; }
    .ap-pasta strong {
        font-size: 32px;
        line-height: 32px;
        letter-spacing: -0.01em;
        font-variant-numeric: tabular-nums;
    }
    .ap-pasta.ap-pasta-vazia strong { font-size: 16px; opacity: 0.55; font-weight: 500; }

    /* Zona de exclusão, visualmente separada do resto */
    .st-key-zona-exclusao button {
        color: var(--ap-danger) !important;
        border-color: var(--ap-danger) !important;
        background: transparent !important;
    }
    .st-key-zona-exclusao button:disabled {
        opacity: 0.45;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def rotulo_situacao(valor):
    """Mostra a situação legível, sem mudar o valor guardado no banco."""
    return {
        "TRANSFERIDO": "Transferido",
        "CONCLUIDO": "Concluído",
        "OUTRO": "Outro",
    }.get(valor, valor)


def destaque_pasta(rotulo, letra, numero):
    """Bloco de hierarquia máxima: para onde o papel vai fisicamente."""
    if letra:
        st.markdown(
            f'<div class="ap-pasta"><span>{rotulo}</span>'
            f"<strong>{letra} - Nº {numero}</strong></div>",
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            '<div class="ap-pasta ap-pasta-vazia"><span>Vai para a pasta</span>'
            "<strong>digite o nome do aluno</strong></div>",
            unsafe_allow_html=True,
        )


# ---------------------------------------------------------------------------
# Cabeçalho
# ---------------------------------------------------------------------------
df_resumo = carregar_dataframe()
total_registros = 0 if df_resumo.empty else len(df_resumo)
total_formatado = f"{total_registros:,}".replace(",", ".")

st.markdown(
    f"""
    <div class="ap-header">
        <div>
            <h1>Arquivo Passivo Escolar</h1>
            <div class="ap-subtitle">Localize a pasta física do aluno</div>
        </div>
        <div class="ap-count">
            <strong>{total_formatado}</strong>
            <span>registros arquivados</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

aba_consulta, aba_cadastro, aba_exportar, aba_editar = st.tabs(
    ["Consultar", "Novo registro", "Exportar / Backup", "Editar registros"]
)

with aba_consulta:
    termo = st.text_input(
        "Pesquisar",
        placeholder="Buscar por nome do aluno, nome da mãe ou nascimento — ex.: 15/03/2008",
        label_visibility="collapsed",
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

        if df.empty:
            st.info(f'Nenhum registro encontrado para "{termo}".')
        else:
            st.caption(
                f"{len(df)} registro(s) encontrado(s) · "
                "a primeira coluna é a localização na prateleira"
            )

            # Só apresentação: nomes legíveis, sem repetir letra/número
            # e com as observações truncadas para não esticar a tabela.
            df_exibicao = df.drop(
                columns=["id", "pasta_letra", "pasta_numero"], errors="ignore"
            ).copy()
            if "situacao" in df_exibicao.columns:
                df_exibicao["situacao"] = df_exibicao["situacao"].map(rotulo_situacao)
            if "observacoes" in df_exibicao.columns:
                df_exibicao["observacoes"] = (
                    df_exibicao["observacoes"].fillna("").astype(str).str.slice(0, 80)
                )
            df_exibicao = df_exibicao.rename(
                columns={
                    "nome_completo": "Aluno",
                    "nome_mae": "Mãe",
                    "data_nascimento": "Nascimento",
                    "situacao": "Situação",
                    "ano_movimentacao": "Ano",
                    "observacoes": "Observações",
                }
            )
            ordem = [
                coluna
                for coluna in [
                    "Pasta / Nº",
                    "Aluno",
                    "Mãe",
                    "Nascimento",
                    "Situação",
                    "Ano",
                    "Observações",
                ]
                if coluna in df_exibicao.columns
            ]
            df_exibicao = df_exibicao[ordem + [c for c in df_exibicao.columns if c not in ordem]]

            st.dataframe(
                df_exibicao,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Pasta / Nº": st.column_config.TextColumn(width="small"),
                    "Aluno": st.column_config.TextColumn(width="large"),
                    "Mãe": st.column_config.TextColumn(width="medium"),
                    "Nascimento": st.column_config.TextColumn(width="small"),
                    "Situação": st.column_config.TextColumn(width="small"),
                    "Ano": st.column_config.NumberColumn(format="%d", width="small"),
                    "Observações": st.column_config.TextColumn(width="medium"),
                },
            )
    else:
        st.info("Nenhum registro cadastrado ainda. Use a aba Novo registro para começar.")

with aba_cadastro:
    st.caption("Digite o nome completo e pressione Enter para calcular a letra e o próximo número.")

    nome_completo = st.text_input(
        "Nome completo *",
        key="cad_nome",
        placeholder="Ex.: Ana Clara Souza",
    )
    letra_auto = extrair_primeira_letra(nome_completo) if nome_completo.strip() else ""
    numero_auto = proximo_numero_letra(letra_auto) if letra_auto else 1

    destaque_pasta("Vai para a pasta", letra_auto, int(numero_auto))

    col1, col2 = st.columns(2, gap="large")
    with col1:
        nome_mae = st.text_input("Nome da mãe")
        data_nascimento = st.text_input(
            "Data de nascimento",
            placeholder="DD/MM/AAAA",
        )
    with col2:
        situacao = st.selectbox(
            "Situação",
            ["TRANSFERIDO", "CONCLUIDO", "OUTRO"],
            format_func=rotulo_situacao,
        )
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

    col_backup, col_csv = st.columns(2, gap="large")
    with col_backup:
        st.markdown("#### Cópia no servidor")
        st.caption("Salva um arquivo .xlsx na pasta backups/, ao lado do sistema.")
        if st.button("Salvar cópia .xlsx em backups/", use_container_width=True):
            caminho = salvar_backup_excel()
            st.success(f"Backup guardado em: {caminho}")

    with col_csv:
        st.markdown("#### Arquivo para baixar")
        st.caption("CSV compatível com Excel, para guardar ou enviar onde quiser.")
        st.download_button(
            label="Baixar CSV (compatível com Excel)",
            data=gerar_csv_bytes(),
            file_name="arquivo_passivo.csv",
            mime="text/csv",
            use_container_width=True,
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

        destaque_pasta(
            "Localização física preservada — não muda ao editar nem ao excluir outros alunos",
            dados["pasta_letra"],
            dados["pasta_numero"],
        )

        with st.form(f"form_editar_{aluno_id}"):
            ed_nome = st.text_input("Nome completo *", value=dados["nome_completo"] or "")
            col1, col2 = st.columns(2, gap="large")
            with col1:
                ed_mae = st.text_input("Nome da mãe", value=dados["nome_mae"] or "")
                ed_nasc = st.text_input(
                    "Data de nascimento",
                    value=dados["data_nascimento"] or "",
                    placeholder="DD/MM/AAAA",
                )
            with col2:
                situacoes = ["TRANSFERIDO", "CONCLUIDO", "OUTRO"]
                idx_sit = situacoes.index(dados["situacao"]) if dados["situacao"] in situacoes else 0
                ed_sit = st.selectbox(
                    "Situação",
                    situacoes,
                    index=idx_sit,
                    format_func=rotulo_situacao,
                )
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
        st.caption("A exclusão não renumera as outras pastas.")
        motivo_exc = st.text_input("Motivo da exclusão (opcional)", key=f"mot_{aluno_id}")
        confirmar_exc = st.checkbox("Confirmo que desejo excluir este registro", key=f"conf_{aluno_id}")

        with st.container(key="zona-exclusao"):
            if st.button(
                "Excluir permanentemente",
                disabled=not confirmar_exc,
                key=f"btn_exc_{aluno_id}",
            ):
                removido = excluir_aluno(aluno_id, motivo=motivo_exc)
                if removido:
                    st.warning(
                        f"Removido **{removido['nome_completo']}** "
                        f"({removido['pasta_letra']}-{removido['pasta_numero']}). "
                        "Os demais números continuam iguais."
                    )
                    st.rerun()
