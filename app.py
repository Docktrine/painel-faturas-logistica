import io
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(
    page_title="Painel Executivo de Custos Logísticos",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
<style>
    div[data-testid="stMetric"] {
        background-color: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-left: 5px solid #2E7D32;
        padding: 16px 20px;
        border-radius: 8px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.04);
    }
    div[data-testid="stMetricLabel"] {
        font-size: 14px;
        font-weight: 600;
        color: #475569;
    }
    div[data-testid="stMetricValue"] {
        font-size: 24px;
        font-weight: 700;
        color: #0F172A;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 12px;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: #F1F5F9;
        border-radius: 6px 6px 0 0;
        padding: 10px 20px;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background-color: #2E7D32 !important;
        color: white !important;
    }
</style>
""",
    unsafe_allow_html=True,
)

senha_correta = st.secrets.get("SENHA_PAINEL", "1234")

if "autenticado" not in st.session_state:
    st.session_state.autenticado = False

if not st.session_state.autenticado:
    st.markdown("<br><br>", unsafe_allow_html=True)
    _, col_c, _ = st.columns([1, 1.3, 1])
    with col_c:
        with st.container(border=True):
            c_img1, c_img2, c_img3 = st.columns([1, 1.2, 1])
            with c_img2:
                try:
                    st.image("logo_grano.jpg", use_container_width=True)
                except Exception:
                    pass

            st.markdown(
                "<h2 style='text-align: center; margin-bottom: 4px;'>🔒 Painel Executivo</h2>"
                "<p style='text-align: center; color: #64748B; font-size: 14px; margin-bottom: 20px;'>"
                "Custos Logísticos & Indicadores de Faturas</p>",
                unsafe_allow_html=True,
            )

            with st.form("form_login"):
                senha_digitada = st.text_input(
                    "Senha gerencial",
                    type="password",
                    placeholder="Digite a senha de acesso...",
                )
                submit_login = st.form_submit_button(
                    "Entrar no Painel",
                    type="primary",
                    use_container_width=True,
                )

                if submit_login:
                    if senha_digitada == senha_correta:
                        st.session_state.autenticado = True
                        st.rerun()
                    else:
                        st.error("Senha incorreta. Tente novamente.")
    st.stop()

MESES = [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
]

CORES_CDS = {
    "Friozem Sapucaia": "#1B5E20",
    "Friozem Colombo": "#43A047",
    "Brasfrigo": "#0D9488",
    "Friosul": "#2563EB",
    "Serbom": "#64748B",
}

def limpar_valor(val):
    if pd.isna(val) or str(val).strip() in ["", "-", "nan", "None"]:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace("R$", "").strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0

def formatar_brl(valor):
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

import csv

def processar_arquivo_faturas(file_bytes, file_name):
    abas_linhas = []
    if file_name.lower().endswith(".csv"):
        texto = file_bytes.decode("utf-8-sig", errors="replace")
        separador = ";" if texto.count(";") > texto.count(",") else ","
        abas_linhas.append(("CSV", list(csv.reader(io.StringIO(texto), delimiter=separador))))
    else:
        excel_file = pd.ExcelFile(io.BytesIO(file_bytes))
        for nome_aba in excel_file.sheet_names:
            df_aba = pd.read_excel(excel_file, sheet_name=nome_aba, header=None)
            abas_linhas.append((nome_aba, df_aba.fillna("").values.tolist()))

    registros_custos = []
    registros_ocupacao = []
    precos_planilha = {}

    for nome_aba, linhas in abas_linhas:
        bloco_atual = None
        modo_quinzenal = False
        ultima_estrutura = "Drive-in"
        aba_upper = nome_aba.upper()

        if "SAPUCAIA" in aba_upper:
            bloco_atual = "Friozem Sapucaia"
        elif "COLOMBO" in aba_upper:
            bloco_atual = "Friozem Colombo"
        elif "BRASFRIGO" in aba_upper:
            bloco_atual = "Brasfrigo"
            modo_quinzenal = True
        elif "FRIOSUL" in aba_upper:
            bloco_atual = "Friosul"
        elif "SERBOM" in aba_upper:
            bloco_atual = "Serbom"
            modo_quinzenal = True

        for idx, row in enumerate(linhas):
            col0 = str(row[0]).strip() if len(row) > 0 and pd.notna(row[0]) else ""
            col1 = str(row[1]).strip() if len(row) > 1 and pd.notna(row[1]) else ""

            if "Acompanhamento Faturas Friozem Sapucaia" in col0:
                bloco_atual = "Friozem Sapucaia"
                modo_quinzenal = False
                ultima_estrutura = "Drive-in"
                continue
            elif "Acompanhamento Faturas Friozem Colombo" in col0:
                prox_linha = linhas[idx + 1] if idx + 1 < len(linhas) else []
                col2_prox = str(prox_linha[2]).strip() if len(prox_linha) > 2 else ""
                col1_prox = str(prox_linha[1]).strip() if len(prox_linha) > 1 else ""
                if col2_prox == "" and col1_prox != "":
                    bloco_atual = "Brasfrigo"
                    modo_quinzenal = True
                else:
                    bloco_atual = "Friozem Colombo"
                    modo_quinzenal = False
                ultima_estrutura = "Drive-in"
                continue
            elif "POSIÇÕES CONTRATADAS 3000" in col0:
                bloco_atual = "Friosul"
                modo_quinzenal = False
                ultima_estrutura = "Drive-in"
            elif col0.startswith("Serbom"):
                bloco_atual = "Serbom"
                modo_quinzenal = True
                ultima_estrutura = "Drive-in"
                continue
            elif "Custo por posição conforme contrato" in col0:
                bloco_atual = None
                break

            if not bloco_atual:
                continue

            if col1 == "1º":
                modo_quinzenal = True
                continue

            if col0 in [
                "",
                "Ocupação Armazenagem",
                "Descrição",
                "Total",
                "Capacidade Contratada Não Utilizada - (Ociosidade)",
                "Custo Capacidade Ociosa",
            ]:
                continue

            def pegar_celula(indice):
                return row[indice] if indice < len(row) else 0

            if "VALOR POR POSIÇÃO" in col0.upper() or "VALOR POR PALETE" in col0.upper():
                for m_idx, mes in enumerate(MESES):
                    if modo_quinzenal:
                        v1 = limpar_valor(pegar_celula(1 + (m_idx * 2)))
                        v2 = limpar_valor(pegar_celula(2 + (m_idx * 2)))
                        p_val = max(v1, v2)
                    else:
                        p_val = limpar_valor(pegar_celula(1 + m_idx))

                    if p_val > 0:
                        precos_planilha[(bloco_atual, ultima_estrutura, m_idx + 1)] = p_val
                        for reg in registros_ocupacao:
                            if (
                                reg["CD"] == bloco_atual
                                and reg["Estrutura"] == ultima_estrutura
                                and reg["Mês_Num"] == (m_idx + 1)
                            ):
                                reg["Custo_Unit"] = p_val
                continue

            if "Posições Contratadas" in col0 or "Posições Utilizadas" in col0:
                tipo_ocup = "Contratada" if "Contratadas" in col0 else "Utilizada"
                estrutura = "Porta-Paletes" if "Porta Paletes" in col0 else "Drive-in"
                ultima_estrutura = estrutura

                contrato_fixo = bloco_atual not in ["Brasfrigo", "Friozem Colombo"]

                for m_idx, mes in enumerate(MESES):
                    mes_num = m_idx + 1
                    if estrutura == "Porta-Paletes":
                        custo_padrao = 128.00
                    elif bloco_atual in ["Friozem Sapucaia", "Friozem Colombo"]:
                        custo_padrao = 77.45
                    elif bloco_atual == "Brasfrigo":
                        custo_padrao = 75.02
                    elif bloco_atual == "Friosul":
                        custo_padrao = 80.00
                    else:
                        custo_padrao = 68.33

                    custo_unit = precos_planilha.get((bloco_atual, estrutura, mes_num), custo_padrao)

                    if modo_quinzenal:
                        v1 = limpar_valor(pegar_celula(1 + (m_idx * 2)))
                        v2 = limpar_valor(pegar_celula(2 + (m_idx * 2)))
                        val = max(v1, v2)
                    else:
                        val = limpar_valor(pegar_celula(1 + m_idx))

                    if val > 0:
                        registros_ocupacao.append({
                            "CD": bloco_atual,
                            "Estrutura": estrutura,
                            "Tipo": tipo_ocup,
                            "Contrato_Fixo": contrato_fixo,
                            "Custo_Unit": custo_unit,
                            "Mês_Num": mes_num,
                            "Mês": mes,
                            "Posições": val,
                        })
                continue

            palavras_extras = [
                "EXTRA",
                "FORA DO HORÁRIO",
                "EXCEDENTE",
                "REPALETIZA",
                "DESCARTE",
                "ETIQUETAGEM",
                "TOMADAS",
                "STRECH",
                "STRETCH",
                "PICKING",
                "SEPARAÇÃO",
                "RECUPERAÇÃO",
                "CONGELAMENTO",
            ]
            categoria = (
                "Custos Extras / Ofensores"
                if any(p in col0.upper() for p in palavras_extras)
                else "Armazenagem / Fixo / Impostos"
            )

            for m_idx, mes in enumerate(MESES):
                if modo_quinzenal:
                    val_mes = limpar_valor(pegar_celula(1 + (m_idx * 2))) + limpar_valor(pegar_celula(2 + (m_idx * 2)))
                else:
                    val_mes = limpar_valor(pegar_celula(1 + m_idx))

                if val_mes > 0:
                    registros_custos.append({
                        "CD": bloco_atual,
                        "Rubrica": col0,
                        "Categoria": categoria,
                        "Mês_Num": m_idx + 1,
                        "Mês": mes,
                        "Valor": val_mes,
                    })

    df_c = pd.DataFrame(registros_custos)
    df_o = pd.DataFrame(registros_ocupacao)

    precos_padrao_pico = {
        "Friozem Colombo": 77.45,
        "Brasfrigo": 75.02,
    }
    novos_picos = []
    if not df_c.empty:
        for cd_nome, preco_fallback in precos_padrao_pico.items():
            df_arm = df_c[
                (df_c["CD"] == cd_nome)
                & (df_c["Rubrica"].str.strip().str.upper() == "ARMAZENAGEM")
            ]
            for _, r_arm in df_arm.iterrows():
                mes_n = int(r_arm["Mês_Num"])
                preco_unit = precos_planilha.get((cd_nome, "Drive-in", mes_n), preco_fallback)

                ja_existe = (
                    not df_o.empty
                    and not df_o[
                        (df_o["CD"] == cd_nome)
                        & (df_o["Tipo"] == "Utilizada")
                        & (df_o["Mês_Num"] == mes_n)
                    ].empty
                )
                if not ja_existe and r_arm["Valor"] > 0:
                    novos_picos.append({
                        "CD": cd_nome,
                        "Estrutura": "Drive-in",
                        "Tipo": "Utilizada",
                        "Contrato_Fixo": False,
                        "Custo_Unit": preco_unit,
                        "Mês_Num": mes_n,
                        "Mês": r_arm["Mês"],
                        "Posições": round(r_arm["Valor"] / preco_unit),
                    })

    if novos_picos:
        df_o = pd.concat([df_o, pd.DataFrame(novos_picos)], ignore_index=True)

    return df_c, df_o

col_logo, col_tit, col_up = st.columns([0.55, 2.05, 1.1])
with col_logo:
    try:
        st.image("logo_grano.jpg", use_container_width=True)
    except Exception:
        st.markdown("### 🌿 GRANO")

with col_tit:
    st.title("Painel Executivo de Custos Logísticos")
    st.caption("Análise consolidada de faturas, ofensores operacionais e ociosidade de armazenagem")

with col_up:
    arquivo = st.file_uploader("Subir planilha mensal (.csv ou .xlsx)", type=["csv", "xlsx"])

if not arquivo:
    st.info("👆 Arraste ou selecione a planilha de Acompanhamento de Faturas para gerar os indicadores.")
    st.stop()

df_custos, df_ocupacao = processar_arquivo_faturas(arquivo.getvalue(), arquivo.name)

col_f1, col_f2 = st.columns([1.2, 1.8])
with col_f1:
    cds_disp = ["Friozem Sapucaia", "Friozem Colombo", "Brasfrigo", "Friosul", "Serbom"]
    cds_presentes = [c for c in cds_disp if c in df_custos["CD"].unique()]
    cds_sel = st.multiselect("Operadores Logísticos (CDs):", cds_presentes, default=cds_presentes)

with col_f2:
    meses_disp = df_custos[["Mês_Num", "Mês"]].drop_duplicates().sort_values("Mês_Num")["Mês"].tolist()
    meses_sel = st.multiselect("Período de Análise (Meses):", meses_disp, default=meses_disp)

if not cds_sel or not meses_sel:
    st.warning("Selecione pelo menos um Operador Logístico e um Mês nos filtros acima.")
    st.stop()

df_filt = df_custos[(df_custos["CD"].isin(cds_sel)) & (df_custos["Mês"].isin(meses_sel))]

total_geral = df_filt["Valor"].sum()
total_extras = df_filt[df_filt["Categoria"] == "Custos Extras / Ofensores"]["Valor"].sum()
pct_extras = (total_extras / total_geral * 100) if total_geral > 0 else 0

qtd_meses = df_filt["Mês"].nunique()
media_mensal = total_geral / qtd_meses if qtd_meses > 0 else 0

meses_ord = sorted(df_filt["Mês_Num"].unique())
ultimo_mes_num = meses_ord[-1]
nome_ult_mes = MESES[ultimo_mes_num - 1]
var_texto = "Primeiro mês da base"

df_cd_base = df_custos[df_custos["CD"].isin(cds_sel)]
if ultimo_mes_num > 1:
    v_ult = df_cd_base[df_cd_base["Mês_Num"] == ultimo_mes_num]["Valor"].sum()
    v_ant = df_cd_base[df_cd_base["Mês_Num"] == (ultimo_mes_num - 1)]["Valor"].sum()
    if v_ant > 0:
        var_pct = ((v_ult - v_ant) / v_ant) * 100
        nome_ant = MESES[ultimo_mes_num - 2]
        var_texto = f"{var_pct:+.1f}% vs. {nome_ant} (Total)"

# Novo cálculo: Gastos Extras no Último Mês Selecionado vs. Mês Anterior
df_ext_base = df_cd_base[df_cd_base["Categoria"] == "Custos Extras / Ofensores"]
ext_ult_mes = df_ext_base[df_ext_base["Mês_Num"] == ultimo_mes_num]["Valor"].sum()
var_ext_texto = "Primeiro mês da base"

if ultimo_mes_num > 1:
    ext_ant_mes = df_ext_base[df_ext_base["Mês_Num"] == (ultimo_mes_num - 1)]["Valor"].sum()
    if ext_ant_mes > 0:
        var_ext_pct = ((ext_ult_mes - ext_ant_mes) / ext_ant_mes) * 100
        nome_ant = MESES[ultimo_mes_num - 2]
        var_ext_texto = f"{var_ext_pct:+.1f}% vs. {nome_ant}"

custo_ociosidade_total = 0.0
if not df_ocupacao.empty:
    df_oc_fixo = df_ocupacao[
        (df_ocupacao["CD"].isin(cds_sel))
        & (df_ocupacao["Mês"].isin(meses_sel))
        & (df_ocupacao["Contrato_Fixo"] == True)
    ]
    if not df_oc_fixo.empty:
        piv_oc = df_oc_fixo.pivot_table(
            index=["CD", "Estrutura", "Mês", "Custo_Unit"],
            columns="Tipo",
            values="Posições",
            aggfunc="sum"
        ).reset_index()
        if "Contratada" in piv_oc.columns and "Utilizada" in piv_oc.columns:
            piv_oc = piv_oc.dropna(subset=["Contratada", "Utilizada"])
            piv_oc["Ociosa"] = (piv_oc["Contratada"] - piv_oc["Utilizada"]).clip(lower=0)
            custo_ociosidade_total = (piv_oc["Ociosa"] * piv_oc["Custo_Unit"]).sum()

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("💰 Custo Total Acumulado", formatar_brl(total_geral))
c2.metric("📅 Média Mensal" if qtd_meses > 1 else f"📅 Total ({nome_ult_mes})", formatar_brl(media_mensal), var_texto, delta_color="inverse")
c3.metric("⚠️ Extras Acumulados", formatar_brl(total_extras), f"{pct_extras:.1f}% do total", delta_color="off")
c4.metric(f"🔥 Extras ({nome_ult_mes})", formatar_brl(ext_ult_mes), var_ext_texto, delta_color="inverse")
c5.metric("📉 Ociosidade (Fixo)", formatar_brl(custo_ociosidade_total), "Posições não usadas", delta_color="off")

st.markdown("<br>", unsafe_allow_html=True)

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "📋 Resumo Executivo",
    "📈 Evolução & Participação",
    "🔥 Raio-X de Ofensores (Extras)",
    "📦 Ocupação vs. Ociosidade",
    "💡 Eficiência & Mapa de Calor",
    "📑 Matriz Detalhada"
])
with tab1:
    st.subheader(f"Parecer Técnico Consolidado — {nome_ult_mes} / Período Selecionado")

    cd_maior_gasto = df_filt.groupby("CD")["Valor"].sum().idxmax()
    val_maior_cd = df_filt.groupby("CD")["Valor"].sum().max()
    pct_maior_cd = (val_maior_cd / total_geral * 100) if total_geral > 0 else 0

    df_ext_filt = df_filt[df_filt["Categoria"] == "Custos Extras / Ofensores"]
    top3_ofensores = (
        df_ext_filt.groupby(["Rubrica", "CD"], as_index=False)["Valor"]
        .sum()
        .sort_values("Valor", ascending=False)
        .head(3)
    )

    col_res1, col_res2 = st.columns(2)

    with col_res1:
        st.markdown("### 1. Comportamento Financeiro & Economia")
        if ultimo_mes_num > 1:
            nome_ant = MESES[ultimo_mes_num - 2]
            diff_total = v_ult - v_ant
            diff_extras = ext_ult_mes - ext_ant_mes

            if diff_total < 0:
                st.success(
                    f"**Redução de Custo Total:** Em **{nome_ult_mes}**, houve uma economia líquida de "
                    f"**{formatar_brl(abs(diff_total))}** ({abs(var_pct):.1f}%) frente a {nome_ant}."
                )
            else:
                st.warning(
                    f"**Aumento de Custo Total:** Em **{nome_ult_mes}**, o faturamento consolidado subiu "
                    f"**{formatar_brl(diff_total)}** ({var_pct:+.1f}%) frente a {nome_ant}, impulsionado pela variação de volume/armazenagem base."
                )

            if diff_extras < 0:
                st.info(
                    f"**Eficiência Operacional (Extras):** Houve uma **economia direta de {formatar_brl(abs(diff_extras))}** "
                    f"em despesas extras/multas em {nome_ult_mes} comparado a {nome_ant} ({var_ext_texto})."
                )
            elif diff_extras > 0:
                st.error(
                    f"**Alerta de Desvios (Extras):** Os gastos com ocorrências extras aumentaram "
                    f"**{formatar_brl(diff_extras)}** em {nome_ult_mes} frente a {nome_ant} ({var_ext_texto})."
                )
        else:
            st.info("Selecione a partir de Fevereiro para habilitar o comparativo de economia mês contra mês.")

        st.markdown(
            f"- **Concentração Orçamentária:** O operador **{cd_maior_gasto}** representa **{pct_maior_cd:.1f}%** "
            f"({formatar_brl(val_maior_cd)}) de todo o custo no período filtrado.\n"
            f"- **Índice de Previsibilidade:** **{(100 - pct_extras):.1f}%** do orçamento foi composto por custos base/armazenagem "
            f"e **{pct_extras:.1f}%** por despesas variáveis/extras."
        )

    with col_res2:
        st.markdown("### 2. Principais Ofensores & Oportunidades")
        if not top3_ofensores.empty:
            st.markdown("**Top 3 Maiores Ofensores de Custo no Período:**")
            for idx_of, row_of in top3_ofensores.iterrows():
                pct_of = (row_of["Valor"] / total_extras * 100) if total_extras > 0 else 0
                st.markdown(
                    f"- **{row_of['Rubrica']}** ({row_of['CD']}): **{formatar_brl(row_of['Valor'])}** "
                    f"({pct_of:.1f}% dos extras)"
                )
        else:
            st.success("Nenhuma despesa extra/ofensor registrada no filtro atual.")

        st.markdown("---")
        st.markdown("**Diagnóstico de Capacidade Contratada:**")
        if custo_ociosidade_total > 0:
            st.warning(
                f"Foram identificados **{formatar_brl(custo_ociosidade_total)}** pagos em posições mínimas fixas não utilizadas. "
                f"Recomenda-se avaliar a revisão do piso contratado ou remanejamento de estoque para otimizar o custo unitário por palete."
            )
        else:
            st.success("Sem desperdício financeiro identificado em contratos de mínimo fixo no período filtrado.")
    st.divider()

    col_sim, col_pico = st.columns([1.1, 1.3])

    with col_sim:
        st.markdown("### 3. Simulador de Economia (Plano de Ação)")
        if total_extras > 0:
            meta_reducao = st.slider(
                "Simular meta de redução nos Custos Extras / Ofensores (%):",
                min_value=5,
                max_value=100,
                value=30,
                step=5,
            )
            economia_projetada = total_extras * (meta_reducao / 100)
            impacto_orcamento = (economia_projetada / total_geral * 100) if total_geral > 0 else 0

            st.success(
                f"🎯 **Economia Projetada:** **{formatar_brl(economia_projetada)}** no período "
                f"(redução de **{impacto_orcamento:.1f}%** no orçamento logístico total)."
            )
        else:
            st.info("Sem custos extras no período filtrado para simular redução.")

    with col_pico:
        st.markdown(f"### 4. Radar de Picos Anormais ({nome_ult_mes})")
        if ultimo_mes_num > 1:
            df_hist_ant = df_cd_base[df_cd_base["Mês_Num"] < ultimo_mes_num]
            df_mes_atual = df_cd_base[df_cd_base["Mês_Num"] == ultimo_mes_num]

            if not df_hist_ant.empty and not df_mes_atual.empty:
                media_hist = df_hist_ant.groupby(["CD", "Rubrica"], as_index=False)["Valor"].mean()
                media_hist.rename(columns={"Valor": "Média_Anterior"}, inplace=True)

                atual_grp = df_mes_atual.groupby(["CD", "Rubrica"], as_index=False)["Valor"].sum()
                atual_grp.rename(columns={"Valor": "Valor_Atual"}, inplace=True)

                df_picos = pd.merge(atual_grp, media_hist, on=["CD", "Rubrica"])
                df_picos = df_picos[df_picos["Média_Anterior"] > 1000]
                df_picos["Desvio_Pct"] = ((df_picos["Valor_Atual"] - df_picos["Média_Anterior"]) / df_picos["Média_Anterior"]) * 100
                df_picos = df_picos[df_picos["Desvio_Pct"] >= 20].sort_values("Desvio_Pct", ascending=False).head(5)

                if not df_picos.empty:
                    df_picos_exib = pd.DataFrame({
                        "CD": df_picos["CD"],
                        "Rubrica": df_picos["Rubrica"],
                        "Média Ant.": df_picos["Média_Anterior"].apply(formatar_brl),
                        nome_ult_mes: df_picos["Valor_Atual"].apply(formatar_brl),
                        "Alta (%)": df_picos["Desvio_Pct"].apply(lambda x: f"+{x:.0f}%"),
                    })
                    st.dataframe(df_picos_exib, use_container_width=True, hide_index=True)
                else:
                    st.success(f"Nenhuma rubrica apresentou salto anormal (+20%) em {nome_ult_mes} frente à média histórica.")
        else:
            st.info("Selecione a partir de Fevereiro para ativar o radar de desvios.")

with tab2:
    soma_tot_cd = (
        df_filt.groupby("CD", as_index=False)["Valor"]
        .sum()
        .sort_values("Valor", ascending=False)
    )
    cols_cards_tot = st.columns(len(soma_tot_cd))
    for idx_cd, (_, row_cd) in enumerate(soma_tot_cd.iterrows()):
        pct_cd = (row_cd["Valor"] / total_geral * 100) if total_geral > 0 else 0
        cols_cards_tot[idx_cd].metric(
            label=f"🏭 {row_cd['CD']}",
            value=formatar_brl(row_cd["Valor"]),
            delta=f"{pct_cd:.1f}% do orçamento",
            delta_color="off",
        )
    st.markdown("<br>", unsafe_allow_html=True)    
    g1, g2 = st.columns([2, 1])
    with g1:
        df_evol = (
            df_filt.groupby(["Mês_Num", "Mês", "CD"], as_index=False)["Valor"]
            .sum()
            .sort_values("Mês_Num")
        )
        fig_evol = px.bar(
            df_evol,
            x="Mês",
            y="Valor",
            color="CD",
            title="Evolução Mensal de Custos por Operador (R$)",
            text_auto=".2s",
            barmode="stack",
            color_discrete_map=CORES_CDS,
        )
        fig_evol.update_layout(
            height=450,
            plot_bgcolor="white",
            paper_bgcolor="white",
            hovermode="x unified",
            yaxis=dict(title="Custo Total (R$)", gridcolor="#F1F5F9"),
            xaxis=dict(title=""),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title=""),
        )
        st.plotly_chart(fig_evol, use_container_width=True)

    with g2:
        df_share = df_filt.groupby("CD", as_index=False)["Valor"].sum()
        fig_rosca = px.pie(
            df_share,
            names="CD",
            values="Valor",
            hole=0.5,
            title="Fatia no Orçamento Total",
            color="CD",
            color_discrete_map=CORES_CDS,
        )
        fig_rosca.update_traces(textposition="inside", textinfo="percent+label")
        fig_rosca.update_layout(
            height=450,
            paper_bgcolor="white",
            showlegend=False,
        )
        st.plotly_chart(fig_rosca, use_container_width=True)

with tab3:
    st.subheader("Ranking dos Maiores Ofensores de Custo (Despesas Extras e Variáveis)")
    df_ext = df_filt[df_filt["Categoria"] == "Custos Extras / Ofensores"]

    if df_ext.empty:
        st.info("Nenhuma despesa extra registrada para os filtros selecionados.")
    else:
        soma_ext_cd = (
            df_ext.groupby("CD", as_index=False)["Valor"]
            .sum()
            .sort_values("Valor", ascending=False)
        )
        cols_cards_ext = st.columns(len(soma_ext_cd))
        for idx_cd, (_, row_cd) in enumerate(soma_ext_cd.iterrows()):
            pct_cd = (row_cd["Valor"] / total_extras * 100) if total_extras > 0 else 0
            cols_cards_ext[idx_cd].metric(
                label=f"🏭 {row_cd['CD']}",
                value=formatar_brl(row_cd["Valor"]),
                delta=f"{pct_cd:.1f}% dos extras",
                delta_color="off",
            )
        st.markdown("<br>", unsafe_allow_html=True)        
        col_r1, col_r2 = st.columns([1.6, 1])
        with col_r1:
            df_rank = (
                df_ext.groupby(["Rubrica", "CD"], as_index=False)["Valor"]
                .sum()
                .sort_values("Valor", ascending=True)
            )
            fig_rank = px.bar(
                df_rank,
                x="Valor",
                y="Rubrica",
                color="CD",
                orientation="h",
                title="Acumulado por Tipo de Ocorrência Extra (R$)",
                text_auto=".2s",
                color_discrete_map=CORES_CDS,
            )
            fig_rank.update_layout(
                height=520,
                plot_bgcolor="white",
                paper_bgcolor="white",
                xaxis=dict(title="Total Gasto (R$)", gridcolor="#F1F5F9"),
                yaxis=dict(title=""),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title=""),
            )
            st.plotly_chart(fig_rank, use_container_width=True)

        with col_r2:
            df_ext_mes = (
                df_ext.groupby(["Mês_Num", "Mês"], as_index=False)["Valor"]
                .sum()
                .sort_values("Mês_Num")
            )
            fig_ext_area = px.area(
                df_ext_mes,
                x="Mês",
                y="Valor",
                markers=True,
                title="Tendência Mensal de Gastos Extras",
                color_discrete_sequence=["#DC2626"],
            )
            fig_ext_area.update_traces(
                line=dict(width=3, color="#DC2626"),
                fillcolor="rgba(220, 38, 38, 0.15)"
            )
            fig_ext_area.update_layout(
                height=520,
                plot_bgcolor="white",
                paper_bgcolor="white",
                xaxis=dict(title=""),
                yaxis=dict(title="Gastos Extras (R$)", gridcolor="#F1F5F9"),
            )
            st.plotly_chart(fig_ext_area, use_container_width=True)
with tab4:
    st.subheader("Capacidade Contratada vs. Posições Utilizadas")
    df_sob_demanda = df_ocupacao[
        (df_ocupacao["CD"].isin(cds_sel))
        & (df_ocupacao["Mês"].isin(meses_sel))
        & (df_ocupacao["Contrato_Fixo"] == False)
    ]
    if not df_sob_demanda.empty:
        piv_sd = df_sob_demanda.pivot_table(
            index=["CD", "Mês_Num", "Mês"],
            columns="Tipo",
            values="Posições",
            aggfunc="sum",
        ).reset_index()

        if "Contratada" in piv_sd.columns and "Utilizada" in piv_sd.columns:
            estouros = piv_sd[piv_sd["Utilizada"] > piv_sd["Contratada"]]
            if not estouros.empty:
                for _, r_est in estouros.iterrows():
                    excesso = int(r_est["Utilizada"] - r_est["Contratada"])
                    st.warning(
                        f"⚠️ **Alerta de Teto ({r_est['CD']} — {r_est['Mês']}):** "
                        f"Utilizadas **{int(r_est['Utilizada'])}** posições contra **{int(r_est['Contratada'])}** contratadas "
                        f"(**+{excesso} posições excedentes**)."
                    )
            else:
                st.info(
                    "ℹ️ **Contratos Sob Demanda (Brasfrigo / Friozem Colombo):** "
                    "Pagamento exclusivo pelo pico utilizado no mês (sem custo de ociosidade) e dentro do limite reservado."
                )
    
    df_oc_filt = df_ocupacao[
        (df_ocupacao["CD"].isin(cds_sel))
        & (df_ocupacao["Mês"].isin(meses_sel))
    ]
    if df_oc_filt.empty:
        st.info("Os operadores/meses selecionados ainda não possuem posições utilizadas preenchidas na planilha.")
    else:
        cols_oc = st.columns(2)
        grupos_oc = list(df_oc_filt.groupby(["CD", "Estrutura"]))

        for i, ((cd_nome, estrut), grupo) in enumerate(grupos_oc):
            grupo_ord = grupo.sort_values("Mês_Num")
            fig_oc = px.line(
                grupo_ord,
                x="Mês",
                y="Posições",
                color="Tipo",
                markers=True,
                title=f"{cd_nome} — {estrut}",
                color_discrete_map={"Contratada": "#94A3B8", "Utilizada": "#2E7D32"},
            )
            fig_oc.update_traces(line=dict(width=3))
            fig_oc.update_layout(
                height=340,
                plot_bgcolor="white",
                paper_bgcolor="white",
                xaxis=dict(title=""),
                yaxis=dict(title="Qtd. Paletes", gridcolor="#F1F5F9"),
            )
            cols_oc[i % 2].plotly_chart(fig_oc, use_container_width=True)

        piv_resumo = df_oc_filt.pivot_table(
            index=["CD", "Estrutura", "Mês", "Custo_Unit", "Contrato_Fixo"],
            columns="Tipo",
            values="Posições",
            aggfunc="sum"
        ).reset_index()

        if "Contratada" in piv_resumo.columns and "Utilizada" in piv_resumo.columns:
            piv_resumo = piv_resumo.dropna(subset=["Contratada", "Utilizada"])
            if not piv_resumo.empty:
                piv_resumo["Sobra"] = (piv_resumo["Contratada"] - piv_resumo["Utilizada"]).clip(lower=0)
                piv_resumo["Pct_Ociosa"] = (piv_resumo["Sobra"] / piv_resumo["Contratada"]) * 100

                fixos = piv_resumo[piv_resumo["Contrato_Fixo"] == True]
                posicoes_pagas_vazias = fixos["Sobra"].sum()
                impacto_financeiro = (fixos["Sobra"] * fixos["Custo_Unit"]).sum()

                titulo_resumo = f"**Resumo de Capacidade ({', '.join(meses_sel) if len(meses_sel) <= 2 else 'Período Selecionado'}):**\n"
                linhas_texto = [titulo_resumo]

                linhas_texto.append("**1. Contratos com Mínimo Fixo (Geram Ociosidade):**")
                if not fixos.empty:
                    for (cd_r, est_r), grp_r in fixos.groupby(["CD", "Estrutura"]):
                        media_oc = grp_r["Pct_Ociosa"].mean()
                        sobra_cd = grp_r["Sobra"].sum()
                        linhas_texto.append(
                            f"- **{cd_r} ({est_r}):** ~{media_oc:.1f}% abaixo do piso ({sobra_cd:,.0f} paletes ociosos)".replace(",", ".")
                        )
                    media_mensal_oc = posicoes_pagas_vazias / max(1, len(meses_sel))
                    linhas_texto.append(
                        f"- **Total de Posições Ociosas Pagas:** {posicoes_pagas_vazias:,.0f} paletes "
                        f"(média de {media_mensal_oc:,.0f} paletes/mês)".replace(",", ".")
                    )
                    linhas_texto.append(f"- **Impacto Financeiro Estimado:** {formatar_brl(impacto_financeiro)}")
                else:
                    linhas_texto.append("- Nenhum contrato fixo selecionado.")

                sob_dem = piv_resumo[piv_resumo["Contrato_Fixo"] == False]
                if not sob_dem.empty:
                    linhas_texto.append("\n**2. Contratos Sob Demanda (Sem Custo de Ociosidade):**")
                    for (cd_r, est_r), grp_r in sob_dem.groupby(["CD", "Estrutura"]):
                        uso_medio = (grp_r["Utilizada"] / grp_r["Contratada"] * 100).mean()
                        linhas_texto.append(
                            f"- **{cd_r} ({est_r}):** ~{uso_medio:.1f}% de utilização do teto reservado (pago apenas o pico usado)"
                        )

                alvo_col = cols_oc[len(grupos_oc) % 2]
                with alvo_col:
                    st.markdown("<br>", unsafe_allow_html=True)
                    st.success("\n".join(linhas_texto))
with tab6:
    st.subheader("Detalhamento Completo por Operador e Rubrica")
    piv = df_filt.pivot_table(
        index=["CD", "Categoria", "Rubrica"],
        columns="Mês",
        values="Valor",
        aggfunc="sum",
        fill_value=0,
    )
    cols_ord = [m for m in MESES if m in piv.columns]
    piv = piv[cols_ord]
    piv["Total Acumulado"] = piv.sum(axis=1)

    st.dataframe(piv.style.format("R$ {:,.2f}"), use_container_width=True, height=500)

    csv_export = piv.reset_index().to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
    st.download_button(
        label="📥 Baixar Tabela Consolidada (.csv)",
        data=csv_export,
        file_name="custos_logisticos_consolidado.csv",
        mime="text/csv",
    )
with tab5:
    st.subheader("Análise de Eficiência Contratual, Fixo vs. Variável e Sazonalidade")

    col_ef1, col_ef2 = st.columns(2)

    with col_ef1:
        df_fv = (
            df_filt.groupby(["Mês_Num", "Mês", "Categoria"], as_index=False)["Valor"]
            .sum()
            .sort_values("Mês_Num")
        )
        fig_fv = px.bar(
            df_fv,
            x="Mês",
            y="Valor",
            color="Categoria",
            title="Composição Mensal: Custo Base vs. Extras/Ofensores (R$)",
            barmode="stack",
            text_auto=".2s",
            color_discrete_map={
                "Armazenagem / Fixo / Impostos": "#2E7D32",
                "Custos Extras / Ofensores": "#DC2626",
            },
        )
        fig_fv.update_layout(
            height=400,
            plot_bgcolor="white",
            paper_bgcolor="white",
            hovermode="x unified",
            xaxis=dict(title=""),
            yaxis=dict(title="Valor (R$)", gridcolor="#F1F5F9"),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title=""),
        )
        st.plotly_chart(fig_fv, use_container_width=True)

    with col_ef2:
        df_oc_util = df_ocupacao[
            (df_ocupacao["CD"].isin(cds_sel))
            & (df_ocupacao["Mês"].isin(meses_sel))
            & (df_ocupacao["Tipo"] == "Utilizada")
        ]
        if df_oc_util.empty:
            st.info("Preencha as 'Posições Utilizadas' na planilha para visualizar o Custo Real por Palete.")
        else:
            pos_mes = df_oc_util.groupby(["CD", "Mês_Num", "Mês"], as_index=False)["Posições"].sum()
            custo_mes = df_filt.groupby(["CD", "Mês_Num", "Mês"], as_index=False)["Valor"].sum()
            df_unit = pd.merge(custo_mes, pos_mes, on=["CD", "Mês_Num", "Mês"]).sort_values("Mês_Num")
            df_unit["Custo_Por_Palete"] = df_unit["Valor"] / df_unit["Posições"]

            fig_unit = px.line(
                df_unit,
                x="Mês",
                y="Custo_Por_Palete",
                color="CD",
                markers=True,
                title="Custo Real Efetivo por Palete Armazenado (R$/Palete)",
                color_discrete_map=CORES_CDS,
            )
            fig_unit.update_traces(line=dict(width=3))
            fig_unit.update_layout(
                height=400,
                plot_bgcolor="white",
                paper_bgcolor="white",
                hovermode="x unified",
                xaxis=dict(title=""),
                yaxis=dict(title="R$ por Palete", gridcolor="#F1F5F9"),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title=""),
            )
            st.plotly_chart(fig_unit, use_container_width=True)
            df_rank_ef = (
                df_unit.groupby("CD", as_index=False)["Custo_Por_Palete"]
                .mean()
                .sort_values("Custo_Por_Palete", ascending=True)
            )
            fig_rank_ef = px.bar(
                df_rank_ef,
                x="Custo_Por_Palete",
                y="CD",
                orientation="h",
                title="Ranking de Eficiência: Custo Médio Real por Palete (R$/Palete)",
                text=df_rank_ef["Custo_Por_Palete"].apply(formatar_brl),
                color="CD",
                color_discrete_map=CORES_CDS,
            )
            fig_rank_ef.update_traces(textposition="outside", cliponaxis=False)
            fig_rank_ef.update_layout(
                height=320,
                plot_bgcolor="white",
                paper_bgcolor="white",
                showlegend=False,
                margin=dict(r=80),
                xaxis=dict(title="Média R$ por Palete Armazenado", gridcolor="#F1F5F9"),
                yaxis=dict(title=""),
            )
            st.plotly_chart(fig_rank_ef, use_container_width=True)
    st.divider()

    st.subheader("Mapa de Calor: Concentração de Gastos por Rubrica e Mês")
    piv_heat = df_filt.pivot_table(
        index="Rubrica",
        columns="Mês",
        values="Valor",
        aggfunc="sum",
        fill_value=0,
    )
    cols_heat = [m for m in MESES if m in piv_heat.columns]
    piv_heat = piv_heat[cols_heat]
    piv_heat["Total_Temp"] = piv_heat.sum(axis=1)
    piv_heat = piv_heat.sort_values("Total_Temp", ascending=False).head(15).drop(columns=["Total_Temp"])

    fig_heat = px.imshow(
        piv_heat,
        labels=dict(x="Mês", y="Rubrica", color="Valor (R$)"),
        aspect="auto",
        color_continuous_scale="Greens",
        text_auto=".2s",
    )
    fig_heat.update_layout(
        height=520,
        paper_bgcolor="white",
        xaxis=dict(title=""),
        yaxis=dict(title=""),
    )
    st.plotly_chart(fig_heat, use_container_width=True)
st.markdown("---")
with st.expander("📧 Gerar Resumo Executivo Automático para E-mail"):
    meses_texto = ", ".join(df_filt["Mês"].unique())
    qtd_cds = df_filt["CD"].nunique()
    qtd_meses = max(1, df_filt["Mês"].nunique())
    media_mes = total_geral / qtd_meses

    df_ext_mail = df_filt[
        df_filt["Categoria"].str.contains("Extra", case=False, na=False)
    ]
    soma_extras_mail = df_ext_mail["Valor"].sum()
    pct_ext = (soma_extras_mail / total_geral * 100) if total_geral > 0 else 0
    pct_base = 100 - pct_ext

    rank_cd = (
        df_filt.groupby("CD", as_index=False)["Valor"]
        .sum()
        .sort_values("Valor", ascending=False)
    )
    linhas_cds = "\n".join(
        [
            f"  - {r['CD']}: {formatar_brl(r['Valor'])} ({(r['Valor']/total_geral*100):.1f}%)"
            for _, r in rank_cd.iterrows()
        ]
    )

    if not df_ext_mail.empty:
        top_3 = (
            df_ext_mail.groupby(["Rubrica", "CD"], as_index=False)["Valor"]
            .sum()
            .sort_values("Valor", ascending=False)
            .head(3)
        )
        linhas_ofensores = "\n".join(
            [
                f"  {i+1}. {r['Rubrica']} ({r['CD']}): {formatar_brl(r['Valor'])}"
                for i, (_, r) in enumerate(top_3.iterrows())
            ]
        )
    else:
        linhas_ofensores = "  - Nenhuma despesa extra registrada no período."

    texto_email = f"""Assunto: Resumo Executivo | Custos Logísticos e Armazenagem ({meses_texto})

Olá, [Nome do Gestor / Diretoria],

Segue o resumo executivo dos indicadores de custos logísticos referentes a {meses_texto} ({qtd_cds} CDs analisados):

1. FECHAMENTO FINANCEIRO CONSOLIDADO
- Custo Total Acumulado: {formatar_brl(total_geral)} (Média mensal: {formatar_brl(media_mes)})
- Composição: {pct_base:.1f}% custos base e {pct_ext:.1f}% despesas extras ({formatar_brl(soma_extras_mail)})

2. PARTICIPAÇÃO POR OPERADOR (CD)
{linhas_cds}

3. PRINCIPAIS OFENSORES (DESPESAS EXTRAS)
{linhas_ofensores}

4. PRÓXIMOS PASSOS E PLANO DE AÇÃO
- [Inserir ação combinada na reunião]

Atenciosamente,
[Seu Nome] — Grano Alimentos S.A."""

    st.caption("Clique no ícone de copiar no canto direito da caixa abaixo:")
    st.code(texto_email, language="text")
    st.download_button(
        label="⬇️ Baixar Resumo (.txt)",
        data=texto_email,
        file_name="resumo_executivo_logistica.txt",
        mime="text/plain",
    )    
