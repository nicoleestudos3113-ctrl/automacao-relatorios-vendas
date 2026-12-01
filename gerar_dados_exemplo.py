"""Gera 2 planilhas de exemplo com estruturas DIFERENTES, para provar que o programa é genérico."""
import random
from datetime import date, timedelta

import numpy as np
import pandas as pd

random.seed(42); np.random.seed(42)
PRODUTOS = {"Notebook": 3500, "Mouse": 80, "Teclado": 150, "Monitor": 900,
            "Headset": 220, "Webcam": 250, "Cadeira Gamer": 1200}

def base(n):
    linhas = []
    for _ in range(n):
        p = random.choice(list(PRODUTOS))
        linhas.append({"data": date(2025, 1, 1) + timedelta(days=random.randint(0, 364)),
                       "produto": p, "qtd": random.randint(1, 10), "preco": float(PRODUTOS[p])})
    return pd.DataFrame(linhas)

def sujar(df):
    df = pd.concat([df, df.sample(20, random_state=1)], ignore_index=True)
    df.loc[df.sample(12, random_state=2).index, df.columns[2]] = np.nan
    df.loc[df.sample(5, random_state=4).index, df.columns[1]] = np.nan
    return df.sample(frac=1, random_state=5).reset_index(drop=True)

# 1) CSV com ';' e nomes em português (quantidade + preço unitário)
a = sujar(base(300))
a.columns = ["Data da Venda", "Produto", "Qtde", "Preço Unitário"]
a.to_csv("vendas_loja_a.csv", index=False, sep=";", encoding="utf-8-sig")

# 2) Excel em inglês, com coluna de total pronta e datas dd/mm/aaaa
b = base(250)
b["revenue"] = b["qtd"] * b["preco"]
b = b[["data", "produto", "qtd", "revenue"]]
b.columns = ["Order Date", "Item", "Quantity", "Revenue"]
b["Order Date"] = pd.to_datetime(b["Order Date"]).dt.strftime("%d/%m/%Y")
b = pd.concat([b, b.sample(10, random_state=1)], ignore_index=True)
b.loc[b.sample(8, random_state=3).index, "Quantity"] = np.nan
b.to_excel("vendas_loja_b.xlsx", index=False)
print("Planilhas de exemplo criadas.")
