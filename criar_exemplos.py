from pathlib import Path
import pandas as pd

meses = {
    "janeiro": [("Camiseta", 1200), ("Boné", 350), ("Calça", 800)],
    "fevereiro": [("Camiseta", 1500), ("Boné", 420), ("Calça", 760)],
    "marco": [("Camiseta", 1100), ("Boné", 500), ("Calça", 900)],
}

pasta = Path("entrada")
pasta.mkdir(exist_ok=True)

for mes, vendas in meses.items():
    tabela = pd.DataFrame(vendas, columns=["produto", "valor"])
    tabela.to_excel(pasta / f"vendas_{mes}.xlsx", index=False)

print("3 planilhas criadas na pasta entrada")