from pathlib import Path
import pandas as pd

arquivos = sorted(Path("entrada").glob("*.xlsx"))
if not arquivos:
    raise SystemExit("Coloque arquivos .xlsx na pasta entrada")

tabelas = []
for arquivo in arquivos:
    tabela = pd.read_excel(arquivo)
    if not {"produto", "valor"}.issubset(tabela.columns):
        raise SystemExit(f"{arquivo.name} precisa das colunas produto e valor")
    tabela["arquivo"] = arquivo.name
    tabelas.append(tabela)

dados = pd.concat(tabelas, ignore_index=True)
por_arquivo = dados.groupby("arquivo", as_index=False)["valor"].sum()
por_produto = dados.groupby("produto", as_index=False)["valor"].sum()
por_produto = por_produto.sort_values("valor", ascending=False)

with pd.ExcelWriter("relatorio.xlsx", engine="openpyxl") as saida:
    dados.to_excel(saida, sheet_name="Dados", index=False)
    por_arquivo.to_excel(saida, sheet_name="Por arquivo", index=False)
    por_produto.to_excel(saida, sheet_name="Por produto", index=False)
    for aba in saida.sheets.values():
        for coluna in "ABC":
            aba.column_dimensions[coluna].width = 25

print(f"Arquivos lidos: {len(arquivos)}")
print(f"Total geral: {dados['valor'].sum()}")
print("Relatório criado: relatorio.xlsx")