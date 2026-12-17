import pandas as pd
import streamlit as st
import numpy as np
import io


st.set_page_config(layout="wide")


colunas = [
  "FILIAL",
  "OPERACAO .",
  "DT. OPERACAO",
  "EMISSAO",
  "NOTA",
  "CLIENTE",
  "NOME",
  "PRODUTO",
  "UNIDADE",
  "DESCRIÇÃO",
  "QTDE",
  "VALOR",
]


MAP_MATERIAL = {
    104195: 38632,  # PALETE MADEIRA 1,00 M
    37108: 38736,   # CHAPATEX
    42069: 38737,   # PALETE MADEIRA 1,05 M (PBR2)
    198214: 38784,  # GFA VIDRO 330ML ÂMBAR
    786238: 38911,  # GARRAFA VERDE         <- conferir
    863059: 39891,  # GARRAFEIRA PRETA      <- conferir
    899599: 40749,  # GARRAFEIRA 24 G 600ML <- conferir
    188005: 38781,  # GARRAFEIRA 12 G 1L    <- conferir
    188006: 38782,  # GFA VIDRO 1L
    27983: 38719,   # GFA VIDRO 635ML ÂMBAR <- conferir
    893605: 84572,  # GARRAFA CORONA 600 ML (Promax) = GARRAFA CORONA 600 ML RGB DECORADA (AG)  <- FALTAVA
    # ---- AMAZONAS ----
    101490: 38620,  # BARRIL CHOPP 50L
    138165: 38773,  # GARRAFEIRA 24 G 600ML ANTARCTICA <- conferir
    30486: 38728,   # GARRAFEIRA 24 G 600ML BRAHMA     <- conferir (pode estar trocado com o 30491)
    30491: 38731,   # GARRAFEIRA 24 G 600ML SKOL       <- conferir (pode estar trocado com o 30486)
}

MAP_FABRICA = {
    "FAB. AQUIRAZ": "F. Aquiraz",
    "F. AQUIRAZ": "F. Aquiraz",
    "AMBEV - F. AQUIRAZ": "F. Aquiraz",
    "F. TERESINA": "F. Teresina",
    "FILIAL TERESINA": "F. Teresina",
    "F. PERNAMBUCO": "F. Pernambuco",
    "F. A. CLARAS": "F. A. Claras",
    "FILIAL ITAPISSUMA": "F. Pernambuco",  # nota 1132491 (Promax) = F. Pernambuco no extrato
    "CDR PARAIBA": "F. Fonte Mata",         # nota 184526 (Promax) = F. Fonte Mata no extrato
    # ---- AMAZONAS ----
    "AMBEV S.A. FILIAL": "F. Manaus",       # saída (operação 9)
    "AMBEV": "F. Manaus",                   # entrada (operação 302)
}

colunas_excluir = [
    "Número do Documento de Material",
    "Descrição do Movimento",
    "Texto de cabeçalho do documento",
    "Referência do Documento de Material"
]

ST_OK = "✅ OK"
ST_DIV = "⚠️ DIVERGENTE"
ST_PROMAX = "🟡 SÓ NO PROMAX"
ST_AMBEV = "🔵 SÓ NA AMBEV"
ST_NOTA = "🟠 NOTA EXISTE NOS DOIS, PRODUTO NÃO"
ST_PERIODO = "🟣 PROVAVELMENTE FORA DO PERÍODO"

cores = {
    ST_OK: "background-color: #1b5e20",
    ST_DIV: "background-color: #b71c1c",
    ST_PROMAX: "background-color: #8d6e00",
    ST_AMBEV: "background-color: #0d47a1",
    ST_NOTA: "background-color: #e65100",
    ST_PERIODO: "background-color: #4a148c",
}

def br(n):
    # Python sempre formata milhar com "," (padrão americano); troco por "." (padrão BR)
    return f"{n:,.0f}".replace(",", ".")


def limpar_codigo(serie):
    """Converte uma coluna de códigos (PRODUTO, NOTA) em número.
    Tenta direto; o que falhar, tenta de novo tirando o "." de milhar (ex.: "104.195" -> 104195).
    O que continuar inválido (vazio, texto, linha de total) vira NaN."""
    num = pd.to_numeric(serie, errors="coerce")
    falhou = num.isna() & serie.notna()
    if falhou.any():
        alt = pd.to_numeric(
            serie[falhou].astype(str).str.replace(".", "", regex=False).str.strip(),
            errors="coerce",
        )
        num = num.where(~falhou, alt)
    return num


st.title("PRODUTOS AG - BALANÇO NOTAS DE ENTRADA E SAIDA (PROMAX E AMBEV)")

arquivos_1 = st.sidebar.file_uploader("Coloque suas notas do promax:", type=["csv", "xlsx"], accept_multiple_files=True, key="uploader_notas")
arquivos_2 = st.sidebar.file_uploader("Coloque o extrato do AG aqui:", type=["csv", "xlsx"], key="uploader_ag")

if arquivos_1 and arquivos_2:
    if arquivos_2.name.endswith(".csv"):
        df_agexportacao = pd.read_csv(arquivos_2, sep=";", encoding="utf-8-sig")
    else:
        df_agexportacao = pd.read_excel(arquivos_2)
    df_agexportacao["Saldo Ambev"] = df_agexportacao["Quantidade de Crédito"] - df_agexportacao["Quantidade de Débito"]
    df_agexportacao = df_agexportacao.drop(columns=colunas_excluir, errors="ignore")

    # o extrato usa outros nomes de coluna; renomeio aqui pra o resto do código continuar igual
    df_agexportacao = df_agexportacao.rename(columns={
        "Nome do Parceiro": "Nome da revenda",
        "Nome": "Nome da fábrica",
        "Material": "Código do material",
        "Descrição do Material": "Descrição do material",
        "Tipo de Material": "Tipo do material",
    })
    df_agexportacao["Data de Lançamento"] = pd.to_datetime(df_agexportacao["Data de Lançamento"], dayfirst=True, errors="coerce")
    df_agexportacao["Mês de referência"] = df_agexportacao["Data de Lançamento"].dt.strftime("%m/%Y")

    dfs = []
    for final in arquivos_1:
        if final.name.endswith(".csv"):
            # thousands/decimal: o Promax usa "." de milhar (49.680 = 49680)
            df_notas = pd.read_csv(final, sep=";", encoding="latin-1", on_bad_lines="skip", thousands=".", decimal=",")
        else:
            df_notas = pd.read_excel(final)
        df_notas.columns = df_notas.columns.str.upper().str.strip()
        empresa = df_notas["EMPRESA"]  # guardo antes de cortar as colunas (Amazonas = empresa 350)
        df_notas = df_notas[colunas]
        # operação 9 = SAIDA, 302 (e qualquer outra) = ENTRADA
        df_notas["TIPO DE MOVIMENTAÇÃO"] = np.where(df_notas["OPERACAO ."] == 9, "SAIDA", "ENTRADA")
        # np.select usa o primeiro valor que bater; se nenhum bater, cai no default (Itapipoca, como era antes)
        df_notas["REVENDA"] = np.select(
            [empresa == 350, df_notas["FILIAL"] == 2],
            ["Amazonia/ Itacoatiara (AM)", "Capitali/Cruz (CE)"],
            default="Capitali/ Itapipoca (CE)",
        )
        dfs.append(df_notas)
    df_final_entrada = pd.concat(dfs, ignore_index=True)

    # ---------- LIMPEZA DE PRODUTO E NOTA (precisam ser números) ----------
    # Linhas de total/rodapé, vazias ou com texto fariam o .astype(int) quebrar mais adiante.
    df_final_entrada["PRODUTO"] = limpar_codigo(df_final_entrada["PRODUTO"])
    df_final_entrada["NOTA"] = limpar_codigo(df_final_entrada["NOTA"])
    invalidas = df_final_entrada["PRODUTO"].isna() | df_final_entrada["NOTA"].isna()
    if invalidas.any():
        st.warning(
            f"⚠️ {int(invalidas.sum())} linha(s) do Promax sem PRODUTO ou NOTA numérico foram ignoradas. "
            "Se não forem linhas de total/rodapé, confira o arquivo de origem:"
        )
        st.dataframe(df_final_entrada.loc[invalidas], hide_index=True)
        df_final_entrada = df_final_entrada[~invalidas].copy()
    df_final_entrada["PRODUTO"] = df_final_entrada["PRODUTO"].astype("int64")
    df_final_entrada["NOTA"] = df_final_entrada["NOTA"].astype("int64")

    # sem renomear: DT. OPERACAO continua existindo, e a EMISSAO é a data que bate com o extrato do AG
    df_final_entrada["DT. OPERACAO"] = pd.to_datetime(df_final_entrada["DT. OPERACAO"], dayfirst=True, errors="coerce")
    df_final_entrada["EMISSAO"] = pd.to_datetime(df_final_entrada["EMISSAO"], dayfirst=True, errors="coerce")

    data_min = df_final_entrada["EMISSAO"].min().date()
    data_max = df_final_entrada["EMISSAO"].max().date()

    col1, col2, col3 = st.columns(3)
    filtro_datamin = col1.date_input("De", value=data_min)
    filtro_datamax = col2.date_input("Até", value=data_max)
    revendas = sorted(df_final_entrada["REVENDA"].dropna().unique())
    revendas_filtro = col3.multiselect("Selecione a Revenda (s):", revendas)

    df_final_entrada1 = df_final_entrada[
        df_final_entrada["REVENDA"].isin(revendas_filtro)
        & df_final_entrada["EMISSAO"].dt.date.between(filtro_datamin, filtro_datamax)
    ]
    df_ag_filtro = df_agexportacao[
        df_agexportacao["Nome da revenda"].isin(revendas_filtro)
        & df_agexportacao["Data de Lançamento"].dt.date.between(filtro_datamin, filtro_datamax)
    ]
    st.header(f"NOTAS - REVENDAS: {revendas_filtro}")
    st.dataframe(df_final_entrada1, hide_index=True)

    st.divider()

    st.header(f"CONFERÊNCIA AMBEV - AG: {revendas_filtro}")

    st.dataframe(df_ag_filtro[[
        "Data de Lançamento",
        "Número da NF-e",
        "Mês de referência",
        "Nome da revenda",
        "Nome da fábrica",
        "Código do material",
        "Descrição do material",
        "Tipo do material",
        "Saldo Ambev",
    ]], hide_index=True)

    st.divider()
    st.header("CONFERÊNCIA POR NOTA E PRODUTO:")

    if not revendas_filtro:
        st.info("Selecione uma revenda lá em cima pra fazer a conferência.")
    else:
        # ---------- CONFERÊNCIA POR NOTA + DATA (Promax x extrato do AG) ----------
        st.divider()

        ext_bruto = df_ag_filtro.dropna(subset=["Número da NF-e"]).copy()
        ext_bruto = ext_bruto.rename(columns={"Nome da revenda": "REVENDA", "Número da NF-e": "NOTA", "Código do material": "MATERIAL"})
        ext_bruto["NOTA"] = ext_bruto["NOTA"].astype("int64")
        ext_bruto["Tipo de Movimento"] = ext_bruto["Tipo de Movimento"].astype(str)

        # Comparo pelo SALDO LÍQUIDO por nota+produto (débito - crédito).
        # Assim, nota que foi lançada, devolvida (Z16) e lançada de novo não conta em dobro,
        # e nota 100% estornada some em vez de virar divergência.
        ext = ext_bruto.groupby(["REVENDA", "NOTA", "MATERIAL"], as_index=False).agg(
            DATA_EXTRATO=("Data de Lançamento", "min"),
            FABRICA_EXTRATO=("Nome da fábrica", "first"),
            DESCRIÇÃO=("Descrição do material", "first"),
            CRED=("Quantidade de Crédito", "sum"),
            DEB=("Quantidade de Débito", "sum"),
            TIPOS_AG=("Tipo de Movimento", lambda x: ",".join(sorted(set(x)))),
        )
        ext["LIQ"] = ext["DEB"] - ext["CRED"]
        ext["ESTORNO_AG"] = (ext["CRED"] > 0) & (ext["DEB"] > 0)
        ext = ext[ext["LIQ"] != 0].copy()
        ext["MOV_EXTRATO"] = np.where(ext["LIQ"] > 0, "ENTRADA", "SAIDA")  # débito = entrada no Promax
        ext["QTD_EXTRATO"] = ext["LIQ"].abs()
        ext_nota = ext[["REVENDA", "NOTA", "MATERIAL", "DATA_EXTRATO", "FABRICA_EXTRATO", "DESCRIÇÃO",
                        "QTD_EXTRATO", "MOV_EXTRATO", "TIPOS_AG", "ESTORNO_AG"]]

        # limites do extrato do AG (pra saber se a nota provavelmente caiu em outro mês)
        ag_todo = df_agexportacao[df_agexportacao["Nome da revenda"].isin(revendas_filtro)]
        ag_min = ag_todo["Data de Lançamento"].min()
        ag_max = ag_todo["Data de Lançamento"].max()

        pn = df_final_entrada1.copy()
        pn["MATERIAL"] = pn["PRODUTO"].map(MAP_MATERIAL).fillna(pn["PRODUTO"]).astype("int64")
        pn["FABRICA_PROMAX"] = pn["NOME"].str.upper().str.strip().map(MAP_FABRICA).fillna(pn["NOME"].str.strip())

        # ---------- AVISO: produto do Promax que não existe no extrato (falta no MAP_MATERIAL) ----------
        materiais_ag = set(df_agexportacao["Código do material"].dropna().astype(int))
        sem_mapa = pn[~pn["MATERIAL"].isin(materiais_ag)][["PRODUTO", "DESCRIÇÃO"]].drop_duplicates()
        if not sem_mapa.empty:
            st.warning(
                "⚠️ Estes produtos do Promax NÃO têm correspondente no extrato do AG. "
                "Provavelmente faltam no MAP_MATERIAL do código. Enquanto isso, as notas que "
                "têm eles vão aparecer como divergência:"
            )
            st.dataframe(sem_mapa, hide_index=True)

        pn = pn.groupby(["REVENDA", "NOTA", "MATERIAL"], as_index=False).agg(
            TIPO=("TIPO DE MOVIMENTAÇÃO", "first"),
            DATA_PROMAX=("EMISSAO", "min"),
            FABRICA_PROMAX=("FABRICA_PROMAX", "first"),
            PRODUTO_PROMAX=("PRODUTO", "first"),
            DESC_PROMAX=("DESCRIÇÃO", "first"),
            QTD_PROMAX=("QTDE", "sum"),
        )

        conf_nota = ext_nota.merge(pn, on=["REVENDA", "NOTA", "MATERIAL"], how="outer", indicator=True)
        conf_nota["DIFERENÇA"] = conf_nota["QTD_PROMAX"].fillna(0) - conf_nota["QTD_EXTRATO"].fillna(0)

        # a NOTA existe dos dois lados? (só o produto é que não casou)
        chaves_promax = set(zip(pn["REVENDA"], pn["NOTA"]))
        chaves_extrato = set(zip(ext_nota["REVENDA"], ext_nota["NOTA"]))
        chave_linha = list(zip(conf_nota["REVENDA"], conf_nota["NOTA"]))
        nota_nos_dois = np.array([c in chaves_promax and c in chaves_extrato for c in chave_linha])

        so_promax = (conf_nota["_merge"] == "right_only") & ~nota_nos_dois
        so_extrato = (conf_nota["_merge"] == "left_only") & ~nota_nos_dois

        # nota emitida ANTES do 1º dia do extrato (lançada no AG no mês anterior)
        m_antes_ag = so_promax & (conf_nota["DATA_PROMAX"] < ag_min)
        # nota emitida no ÚLTIMO dia do extrato (pode entrar no AG só no mês seguinte)
        m_fim_ag = so_promax & (conf_nota["DATA_PROMAX"] >= ag_max)
        # saída que está no AG mas tem número MENOR que a 1ª saída do Promax do período = emitida no mês anterior
        min_saida = pn[pn["TIPO"] == "SAIDA"].groupby("REVENDA")["NOTA"].min()
        m_antes_promax = so_extrato & (conf_nota["MOV_EXTRATO"] == "SAIDA") & (conf_nota["NOTA"] < conf_nota["REVENDA"].map(min_saida))
        m_periodo = (m_antes_ag | m_fim_ag | m_antes_promax).to_numpy()

        conf_nota["STATUS"] = np.select(
            [
                (conf_nota["_merge"] != "both") & nota_nos_dois,
                m_periodo,
                conf_nota["_merge"] == "right_only",
                conf_nota["_merge"] == "left_only",
                conf_nota["DIFERENÇA"].abs() < 0.01,
            ],
            [ST_NOTA, ST_PERIODO, ST_PROMAX, ST_AMBEV, ST_OK],
            default=ST_DIV,
        )

        # coluna de observação explicando o motivo
        obs = pd.Series("", index=conf_nota.index)
        def add_obs(mask, texto):
            mask = pd.Series(np.asarray(mask), index=conf_nota.index).fillna(False)
            obs.loc[mask] = obs.loc[mask].where(obs.loc[mask] == "", obs.loc[mask] + " | ") + texto
        add_obs((conf_nota["_merge"] != "both") & nota_nos_dois, "A nota está no Promax e no AG, mas este produto só aparece de um lado. Conferir a linha deste produto na nota.")
        add_obs(m_antes_ag, "Nota emitida antes do 1º dia do extrato do AG. Provavelmente foi lançada no AG no mês anterior. Conferir no extrato do mês passado.")
        add_obs(m_fim_ag, "Nota emitida no último dia do extrato. O AG pode lançar só no mês seguinte. Conferir no próximo extrato.")
        add_obs(m_antes_promax, "Saída emitida antes do período do Promax (número menor que a 1ª nota do mês). Conferir no Promax do mês anterior.")
        add_obs(conf_nota["ESTORNO_AG"].fillna(False).astype(bool), "O AG lançou débito e crédito nesta nota (devolução/estorno). A quantidade mostrada é o saldo líquido.")
        add_obs(conf_nota["TIPOS_AG"].fillna("").str.contains("621"), "Movimento tipo 621 no AG, diferente dos usuais (Z15/Z16/Z90). Conferir se é uma nota normal.")
        conf_nota["OBSERVAÇÃO"] = obs
        conf_nota = conf_nota.drop(columns="_merge")
        MAP_INVERSO = {ambev: promax for promax, ambev in MAP_MATERIAL.items()}
        conf_nota["DESCRIÇÃO"] = conf_nota["DESCRIÇÃO"].fillna(conf_nota["DESC_PROMAX"])
        conf_nota["PRODUTO_PROMAX"] = conf_nota["PRODUTO_PROMAX"].fillna(conf_nota["MATERIAL"].map(MAP_INVERSO))
        conf_nota = conf_nota[[
            "REVENDA", "NOTA", "DATA_PROMAX", "DATA_EXTRATO", "TIPO",
            "FABRICA_PROMAX", "FABRICA_EXTRATO",
            "PRODUTO_PROMAX", "MATERIAL", "DESCRIÇÃO",
            "QTD_PROMAX", "QTD_EXTRATO", "DIFERENÇA", "STATUS", "TIPOS_AG", "OBSERVAÇÃO",
        ]]

        # ---------- RESUMO DO PERÍODO (estilo extrato de banco) ----------
        st.subheader("RESUMO DO PERÍODO")
        st.caption(f"De {filtro_datamin:%d/%m/%Y} até {filtro_datamax:%d/%m/%Y} — {', '.join(revendas_filtro)}")

        def notas(df, col, mov):
            return df.loc[df[col] == mov, "NOTA"].nunique()

        pe, ps = notas(pn, "TIPO", "ENTRADA"), notas(pn, "TIPO", "SAIDA")
        ae, as_ = notas(ext, "MOV_EXTRATO", "ENTRADA"), notas(ext, "MOV_EXTRATO", "SAIDA")

        r1 = st.columns(4)
        r1[0].metric("Notas de ENTRADA no Promax", pe)
        r1[1].metric("Notas de ENTRADA no EXTRATO AMBEV", ae, delta=int(ae - pe), delta_color="red")
        r1[2].metric("Notas de SAÍDA no Promax", ps)
        r1[3].metric("Notas de SAÍDA no EXTRATO AMBEV", as_, delta=int(as_ - ps), delta_color="red")

        r2 = st.columns(4)
        qpe = pn.loc[pn["TIPO"] == "ENTRADA", "QTD_PROMAX"].sum()
        qae = ext.loc[ext["MOV_EXTRATO"] == "ENTRADA", "QTD_EXTRATO"].sum()
        qps = pn.loc[pn["TIPO"] == "SAIDA", "QTD_PROMAX"].sum()
        qas = ext.loc[ext["MOV_EXTRATO"] == "SAIDA", "QTD_EXTRATO"].sum()
        r2[0].metric("Qtd ENTRADAS Promax", br(qpe))
        r2[1].metric("DÉBITO NO EXTRATO AMBEV(SAÍDA REVENDA)", br(qae), delta=br(qae - qpe), delta_color="red")
        r2[2].metric("Qtd SAÍDAS Promax", br(qps))
        r2[3].metric("CRÉDITO NO EXTRATO AMBEV(ENTRADA REVENDA)", br(qas), delta=br(qas - qps), delta_color="red")

        # por produto: entradas e saídas de cada lado, e a diferença
        prod_prom = pn.pivot_table(index="MATERIAL", columns="TIPO", values="QTD_PROMAX", aggfunc="sum", fill_value=0)
        prod_prom = prod_prom.reindex(columns=["ENTRADA", "SAIDA"], fill_value=0)
        prod_prom.columns = ["ENTRADAS_PROMAX", "SAIDAS_PROMAX"]
        prod_ag = ext.pivot_table(index="MATERIAL", columns="MOV_EXTRATO", values="QTD_EXTRATO", aggfunc="sum", fill_value=0)
        prod_ag = prod_ag.reindex(columns=["ENTRADA", "SAIDA"], fill_value=0)
        prod_ag.columns = ["ENTRADAS_AG", "SAIDAS_AG"]
        resumo = prod_prom.join(prod_ag, how="outer").fillna(0).reset_index()
        resumo["DIF_ENTRADAS"] = resumo["ENTRADAS_PROMAX"] - resumo["ENTRADAS_AG"]
        resumo["DIF_SAIDAS"] = resumo["SAIDAS_PROMAX"] - resumo["SAIDAS_AG"]
        nomes = conf_nota.drop_duplicates("MATERIAL").set_index("MATERIAL")["DESCRIÇÃO"]
        resumo.insert(1, "DESCRIÇÃO", resumo["MATERIAL"].map(nomes))
        st.dataframe(resumo.style.format({c: br for c in resumo.columns[2:]}), hide_index=True, use_container_width=True)

        st.subheader("DETALHE POR NOTA E PRODUTO")
        n1, n2, n3, n4, n5, n6 = st.columns(6)
        n1.metric(ST_OK, int((conf_nota["STATUS"] == ST_OK).sum()))
        n2.metric(ST_DIV, int((conf_nota["STATUS"] == ST_DIV).sum()))
        n3.metric(ST_PROMAX, int((conf_nota["STATUS"] == ST_PROMAX).sum()))
        n4.metric(ST_AMBEV, int((conf_nota["STATUS"] == ST_AMBEV).sum()))
        n5.metric(ST_NOTA, int((conf_nota["STATUS"] == ST_NOTA).sum()))
        n6.metric(ST_PERIODO, int((conf_nota["STATUS"] == ST_PERIODO).sum()))

        status_nota = st.multiselect("Filtrar status (notas):", sorted(conf_nota["STATUS"].unique()), default=sorted(conf_nota["STATUS"].unique()))
        conf_nota_vis = conf_nota[conf_nota["STATUS"].isin(status_nota)]

        tabela_nota = conf_nota_vis.style.apply(lambda linha: [cores.get(linha["STATUS"], "")] * len(linha), axis=1)
        tabela_nota = tabela_nota.format({
            "DATA_PROMAX": "{:%d/%m/%Y}",
            "DATA_EXTRATO": "{:%d/%m/%Y}",
            "PRODUTO_PROMAX": "{:.0f}",
            "QTD_PROMAX": "{:.2f}",
            "QTD_EXTRATO": "{:.2f}",
            "DIFERENÇA": "{:.2f}",
        }, na_rep="—")
        st.dataframe(tabela_nota, hide_index=True, use_container_width=True)

        # ---------- EXCEL BEM FORMATADO ----------
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        cores_excel = {  # cores claras (leitura boa no Excel)
            ST_OK: "E8F5E9",
            ST_DIV: "FFCDD2",
            ST_PROMAX: "FFF3C4",
            ST_AMBEV: "DCEBFA",
            ST_NOTA: "FFE0B2",
            ST_PERIODO: "E8DDF5",
        }
        ordem = [
            "REVENDA", "NOTA", "STATUS", "TIPO",
            "DATA_PROMAX", "DATA_EXTRATO", "FABRICA_PROMAX", "FABRICA_EXTRATO",
            "PRODUTO_PROMAX", "MATERIAL", "DESCRIÇÃO",
            "QTD_PROMAX", "QTD_EXTRATO", "DIFERENÇA", "TIPOS_AG", "OBSERVAÇÃO",
        ]

        def preparar(df):
            d = df.sort_values(["NOTA", "MATERIAL"]).copy()
            for c in ["DATA_PROMAX", "DATA_EXTRATO"]:
                d[c] = pd.to_datetime(d[c]).dt.date  # tira o "00:00:00"
            return d[ordem]

        def formatar_aba(ws):
            borda = Border(bottom=Side(style="thin", color="DDDDDD"))
            cab = {c.value: c.column for c in ws[1]}
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F3864")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[1].height = 30
            ws.freeze_panes = "D2"          # trava cabeçalho + REVENDA/NOTA/STATUS
            ws.auto_filter.ref = ws.dimensions
            larg = {"REVENDA": 20, "NOTA": 11, "STATUS": 36, "TIPO": 10, "DATA_PROMAX": 13, "DATA_EXTRATO": 13,
                    "FABRICA_PROMAX": 16, "FABRICA_EXTRATO": 16, "PRODUTO_PROMAX": 15, "MATERIAL": 11,
                    "DESCRIÇÃO": 42, "QTD_PROMAX": 13, "QTD_EXTRATO": 13, "DIFERENÇA": 12,
                    "TIPOS_AG": 11, "OBSERVAÇÃO": 80}
            for nome, col in cab.items():
                ws.column_dimensions[get_column_letter(col)].width = larg.get(nome, 14)
            for row in ws.iter_rows(min_row=2):
                status = row[cab["STATUS"] - 1].value
                cor = cores_excel.get(status)
                for c in row:
                    if cor:
                        c.fill = PatternFill("solid", fgColor=cor)
                    c.border = borda
                for nome in ("DATA_PROMAX", "DATA_EXTRATO"):
                    row[cab[nome] - 1].number_format = "DD/MM/YYYY"
                    row[cab[nome] - 1].alignment = Alignment(horizontal="center")
                for nome in ("QTD_PROMAX", "QTD_EXTRATO", "DIFERENÇA"):
                    row[cab[nome] - 1].number_format = "#,##0.##;-#,##0.##;0"
                for nome in ("NOTA", "MATERIAL", "PRODUTO_PROMAX", "TIPO", "TIPOS_AG"):
                    row[cab[nome] - 1].alignment = Alignment(horizontal="center")
                    if nome in ("NOTA", "MATERIAL", "PRODUTO_PROMAX"):
                        row[cab[nome] - 1].number_format = "0"

        buffer_nota = io.BytesIO()
        with pd.ExcelWriter(buffer_nota, engine="openpyxl") as w:
            preparar(conf_nota).to_excel(w, sheet_name="TUDO", index=False)
            abas = {
                "OK": ST_OK,
                "DIVERGENTE": ST_DIV,
                "SO_PROMAX": ST_PROMAX,
                "SO_EXTRATO": ST_AMBEV,
                "NOTA_OK_PRODUTO_NAO": ST_NOTA,
                "FORA_DO_PERIODO": ST_PERIODO,
            }
            for nome_aba, status in abas.items():
                preparar(conf_nota[conf_nota["STATUS"] == status]).to_excel(w, sheet_name=nome_aba, index=False)
            for ws in w.book.worksheets:
                formatar_aba(ws)
        st.download_button(label="Baixe a CONFERÊNCIA POR NOTA, separado por status:", data=buffer_nota.getvalue(), file_name="conferencia_notas_extrato.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_nota")

    # ---------- BASE GERAL: Promax (entrada + saída) + AG, de TODAS as revendas ----------
    # não depende do filtro de revenda lá de cima: pega Itapipoca, Cruz e Amazonas de uma vez (respeita só o "De/Até")
    st.divider()
    st.header("BASE GERAL (PROMAX + AG) - TODAS AS REVENDAS")

    todas_revendas = sorted(df_final_entrada["REVENDA"].dropna().unique())
    inverso = {ambev: promax for promax, ambev in MAP_MATERIAL.items()}

    g_promax_base = df_final_entrada[
        df_final_entrada["EMISSAO"].dt.date.between(filtro_datamin, filtro_datamax)
    ]
    g_promax = pd.DataFrame({
        "ORIGEM": "PROMAX",
        "REVENDA": g_promax_base["REVENDA"],
        "NOTA": g_promax_base["NOTA"].astype("Int64"),
        "DATA": g_promax_base["EMISSAO"],
        "TIPO": g_promax_base["TIPO DE MOVIMENTAÇÃO"],
        "FABRICA": g_promax_base["NOME"].str.upper().str.strip().map(MAP_FABRICA).fillna(g_promax_base["NOME"].str.strip()),
        "PRODUTO_PROMAX": g_promax_base["PRODUTO"],
        "MATERIAL": g_promax_base["PRODUTO"].map(MAP_MATERIAL).fillna(g_promax_base["PRODUTO"]).astype("Int64"),
        "DESCRIÇÃO": g_promax_base["DESCRIÇÃO"],
        "QTDE": g_promax_base["QTDE"],
        "TIPO_MOV_AG": "",
    })

    g_ag_base = df_agexportacao[
        df_agexportacao["Nome da revenda"].isin(todas_revendas)
        & df_agexportacao["Data de Lançamento"].dt.date.between(filtro_datamin, filtro_datamax)
    ]
    g_ag = pd.DataFrame({
        "ORIGEM": "AG",
        "REVENDA": g_ag_base["Nome da revenda"],
        "NOTA": g_ag_base["Número da NF-e"].astype("Int64"),
        "DATA": g_ag_base["Data de Lançamento"],
        "TIPO": np.where(g_ag_base["Quantidade de Débito"] > 0, "ENTRADA", "SAIDA"),  # débito no AG = entrada no Promax
        "FABRICA": g_ag_base["Nome da fábrica"],
        "PRODUTO_PROMAX": g_ag_base["Código do material"].map(inverso),
        "MATERIAL": g_ag_base["Código do material"].astype("Int64"),
        "DESCRIÇÃO": g_ag_base["Descrição do material"],
        "QTDE": g_ag_base["Quantidade de Crédito"] + g_ag_base["Quantidade de Débito"],
        "TIPO_MOV_AG": g_ag_base["Tipo de Movimento"].astype(str),
    })

    df_geral = pd.concat([g_promax, g_ag], ignore_index=True)
    df_geral["DATA"] = pd.to_datetime(df_geral["DATA"]).dt.date
    df_geral = df_geral.sort_values(["REVENDA", "NOTA", "MATERIAL", "ORIGEM"]).reset_index(drop=True)

    st.caption(f"{', '.join(todas_revendas)} — {len(g_promax)} linhas do Promax + {len(g_ag)} linhas do AG")
    st.dataframe(df_geral, hide_index=True, use_container_width=True)

    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
    buffer_2 = io.BytesIO()
    with pd.ExcelWriter(buffer_2, engine="openpyxl") as o:
        df_geral.to_excel(o, sheet_name="GERAL", index=False)
        ws = o.sheets["GERAL"]
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        larg = {"ORIGEM": 10, "REVENDA": 26, "NOTA": 11, "DATA": 12, "TIPO": 10, "FABRICA": 16,
                "PRODUTO_PROMAX": 15, "MATERIAL": 11, "DESCRIÇÃO": 42, "QTDE": 12, "TIPO_MOV_AG": 12}
        for col in ws[1]:
            ws.column_dimensions[get_column_letter(col.column)].width = larg.get(col.value, 14)
        cab = {c.value: c.column - 1 for c in ws[1]}
        for row in ws.iter_rows(min_row=2):
            row[cab["DATA"]].number_format = "DD/MM/YYYY"
            row[cab["QTDE"]].number_format = "#,##0.##"
            fundo = "FFF8E1" if row[cab["ORIGEM"]].value == "PROMAX" else "E3F2FD"  # amarelo = Promax, azul = AG
            for c in row:
                c.fill = PatternFill("solid", fgColor=fundo)
    st.download_button(label="Baixe a BASE GERAL (Promax + AG, todas as revendas):", data=buffer_2.getvalue(), file_name="base_geral_promax_ag.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="download_geral")

else:
    st.info("Coloque as notas do Promax e o arquivo do AG na barra lateral pra começar.")
