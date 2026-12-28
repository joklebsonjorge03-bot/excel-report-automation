import io
import re
from urllib.request import urlopen

import pandas as pd
import streamlit as st

COLUNAS = {"produto", "valor"}


def baixar_google(link):
    achado = re.match(r"https://docs\.google\.com/spreadsheets/d/([\w-]+)", link)
    if not achado:
        raise ValueError("isso não é um link do Google Sheets")
    url = f"https://docs.google.com/spreadsheets/d/{achado.group(1)}/export?format=xlsx"
    try:
        with urlopen(url, timeout=20) as resposta:
            conteudo = resposta.read()
    except OSError:
        conteudo = b""
    if not conteudo.startswith(b"PK"):
        raise ValueError("não consegui abrir. Confira se o acesso por link está liberado")
    return io.BytesIO(conteudo)


def preparar(arquivo, nome):
    tabela = pd.read_excel(arquivo)
    tabela.columns = [str(c).strip().lower() for c in tabela.columns]
    if not COLUNAS.issubset(tabela.columns):
        raise ValueError("faltam as colunas produto e valor")
    tabela = tabela.dropna(how="all")
    tabela["valor"] = pd.to_numeric(tabela["valor"], errors="coerce")
    if tabela[["produto", "valor"]].isna().any().any():
        raise ValueError("há linhas sem produto ou com valor que não é número")
    tabela["produto"] = tabela["produto"].astype(str).str.strip()
    tabela["arquivo"] = nome
    return tabela


def gerar_excel(abas):
    saida = io.BytesIO()
    with pd.ExcelWriter(saida, engine="openpyxl") as escritor:
        for nome, tabela in abas.items():
            tabela.to_excel(escritor, sheet_name=nome, index=False)
        for aba in escritor.sheets.values():
            for linha in aba.iter_rows():
                for celula in linha:
                    # texto que começa com "=" continua sendo texto, não fórmula
                    if isinstance(celula.value, str) and celula.value.startswith("="):
                        celula.data_type = "s"
            for coluna in aba.columns:
                aba.column_dimensions[coluna[0].column_letter].width = 25
    return saida.getvalue()


st.set_page_config(page_title="Junte suas planilhas", page_icon="📊")
st.title("📊 Junte suas planilhas")
st.write(
    "Cada planilha precisa das colunas **produto** e **valor**. "
    "Só a primeira aba de cada uma é lida."
)

aba_envio, aba_relatorio = st.tabs(["Enviar planilhas", "Relatório geral"])

with aba_envio:
    origem = st.radio("De onde vêm as planilhas?", ["Excel", "Google Sheets"], horizontal=True)
    if origem == "Excel":
        enviados = st.file_uploader(
            "Escolha uma ou várias planilhas", type="xlsx", accept_multiple_files=True
        )
        fontes = [(arquivo.name, arquivo) for arquivo in enviados]
    else:
        st.warning(
            "Libere cada planilha como 'Qualquer pessoa com o link: Leitor'. "
            "Não use dados sigilosos e desative o link depois."
        )
        texto = st.text_area("Cole um link por linha")
        links = [linha.strip() for linha in texto.splitlines() if linha.strip()]
        fontes = [(f"Planilha {i}", link) for i, link in enumerate(links, 1)]

if not fontes:
    with aba_relatorio:
        st.info("Envie as planilhas na primeira aba para ver o relatório.")
    st.stop()

tabelas = []
for nome, fonte in fontes:
    try:
        arquivo = baixar_google(fonte) if isinstance(fonte, str) else fonte
        tabelas.append(preparar(arquivo, nome))
    except Exception as erro:
        motivo = str(erro) if isinstance(erro, ValueError) else "arquivo inválido"
        with aba_envio:
            st.error(f"{nome}: {motivo}.")
        with aba_relatorio:
            st.info("Corrija o erro na primeira aba para gerar o relatório.")
        st.stop()

dados = pd.concat(tabelas, ignore_index=True)
por_arquivo = dados.groupby("arquivo", as_index=False)["valor"].sum()
por_produto = dados.groupby("produto", as_index=False)["valor"].sum()
por_produto = por_produto.sort_values("valor", ascending=False)

with aba_envio:
    st.success(f"{len(tabelas)} planilha(s) lida(s). Abra a aba Relatório geral.")

with aba_relatorio:
    total = f"{dados['valor'].sum():,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    col1, col2, col3 = st.columns(3)
    col1.metric("Planilhas", len(tabelas))
    col2.metric("Linhas", len(dados))
    col3.metric("Total geral", total)

    st.subheader("Total por produto")
    st.bar_chart(por_produto, x="produto", y="valor")
    st.dataframe(por_produto, hide_index=True)
    st.subheader("Total por planilha")
    st.dataframe(por_arquivo, hide_index=True)
    st.subheader("Dados unidos")
    st.dataframe(dados, hide_index=True)

    destino = st.radio("Onde vai abrir o relatório?", ["Excel", "Google Sheets"], horizontal=True)
    st.download_button(
        "⬇️ Exportar planilha nova",
        data=gerar_excel(
            {"Dados": dados, "Por arquivo": por_arquivo, "Por produto": por_produto}
        ),
        file_name="relatorio.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    if destino == "Google Sheets":
        st.write("Depois de baixar, abra uma planilha nova e use Arquivo → Importar → Fazer upload.")
        st.link_button("Abrir planilha nova no Google", "https://sheets.new")
