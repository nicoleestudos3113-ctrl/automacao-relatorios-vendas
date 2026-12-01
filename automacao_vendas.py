"""
Automação Inteligente de Relatórios de Vendas
---------------------------------------------
Funciona com QUALQUER planilha de vendas (CSV ou Excel). O programa descobre
sozinho quais colunas são data, produto, quantidade, preço e total.

Uso:
    python automacao_vendas.py                      # abre uma janela para escolher o arquivo
    python automacao_vendas.py planilha.xlsx        # um arquivo
    python automacao_vendas.py a.csv b.xlsx         # vários arquivos
    python automacao_vendas.py pasta_com_planilhas  # todos os CSV/Excel da pasta
"""
import re
import sys
import unicodedata
import warnings
from pathlib import Path

import matplotlib
matplotlib.use("Agg")  # gera imagens sem abrir janelas
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")

TOP_N = 5
EXTENSOES = {".csv", ".txt", ".xlsx", ".xls", ".xlsm"}

# Nomes (já normalizados) que cada coluna costuma ter em planilhas reais
SINONIMOS = {
    "data": ["data", "date", "datavenda", "datadavenda", "dtvenda", "datapedido",
             "datadopedido", "dataemissao", "datacompra", "dia", "orderdate", "saledate"],
    "produto": ["produto", "product", "item", "descricao", "nomeproduto", "nomedoproduto",
                "mercadoria", "sku", "artigo", "productname", "description"],
    "quantidade": ["quantidade", "qtd", "qtde", "qt", "quantity", "qty", "unidades",
                   "volume", "quant"],
    "preco_unitario": ["precounitario", "preco", "valorunitario", "vlunitario", "vlrunitario",
                       "unitprice", "price", "precounit", "valorunit"],
    "total": ["total", "faturamento", "valortotal", "receita", "revenue", "sales", "vendas",
              "valor", "amount", "totalvenda", "vltotal", "vlrtotal", "subtotal"],
}
NOMES_AMIGAVEIS = {
    "data": "DATA da venda", "produto": "PRODUTO", "quantidade": "QUANTIDADE",
    "preco_unitario": "PREÇO UNITÁRIO", "total": "VALOR TOTAL da venda",
}


# ------------------------------ utilitários ------------------------------
def normalizar(texto) -> str:
    texto = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", texto.lower())


def para_numero(serie: pd.Series) -> pd.Series:
    """Converte 'R$ 1.234,56', '1234.56', '12,5' etc. em número."""
    if pd.api.types.is_numeric_dtype(serie):
        return serie.astype(float)

    def conv(v):
        if pd.isna(v):
            return None
        s = re.sub(r"[^\d,.\-]", "", str(v))
        if not s:
            return None
        if "," in s and "." in s:  # o separador decimal é o que aparece por último
            s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
        elif "," in s:
            s = s.replace(",", ".")
        return s

    return pd.to_numeric(serie.map(conv), errors="coerce")


def para_data(serie: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(serie):
        return serie
    return pd.to_datetime(serie, errors="coerce", dayfirst=True)


# ------------------------------- 1. LEITURA ------------------------------
def ler_planilha(caminho: Path) -> pd.DataFrame:
    ext = caminho.suffix.lower()
    if ext in (".xlsx", ".xls", ".xlsm"):
        df = pd.read_excel(caminho)  # primeira aba
    else:
        for enc in ("utf-8-sig", "latin-1"):
            try:
                df = pd.read_csv(caminho, sep=None, engine="python", encoding=enc)  # detecta , ; \t
                break
            except UnicodeDecodeError:
                continue
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all").dropna(axis=1, how="all")
    print(f"[1/8] Planilha lida: {len(df)} registros, {len(df.columns)} colunas")
    return df


# ---------------------- DETECÇÃO AUTOMÁTICA DE COLUNAS -------------------
def detectar_colunas(df: pd.DataFrame) -> dict:
    """Retorna {papel: nome_da_coluna_na_planilha}. Pergunta ao usuário só se necessário."""
    norm = {c: normalizar(c) for c in df.columns}
    achadas, usadas = {}, set()

    # 1ª passada: nome idêntico a um sinônimo; 2ª: nome contém um sinônimo
    for modo in ("exato", "contem"):
        for papel, sins in SINONIMOS.items():
            if papel in achadas:
                continue
            for col, n in norm.items():
                if col in usadas:
                    continue
                if (modo == "exato" and n in sins) or (modo == "contem" and any(s in n for s in sins if len(s) > 3)):
                    achadas[papel] = col
                    usadas.add(col)
                    break

    # Plano B: descobre pelo conteúdo
    if "data" not in achadas:
        for col in df.columns:
            if col not in usadas and df[col].dtype == object and para_data(df[col]).notna().mean() > 0.8:
                achadas["data"] = col; usadas.add(col); break
    if "produto" not in achadas:
        textos = [c for c in df.columns if c not in usadas and df[c].dtype == object]
        if textos:
            col = min(textos, key=lambda c: df[c].nunique())  # poucas categorias = produto
            achadas["produto"] = col; usadas.add(col)

    # O mínimo necessário: data, produto e (total OU quantidade+preço)
    tem_valor = "total" in achadas or ("quantidade" in achadas and "preco_unitario" in achadas)
    obrigatorias = ["data", "produto"] + ([] if tem_valor else ["total"])
    for papel in obrigatorias:
        if papel not in achadas:
            achadas[papel] = perguntar_coluna(df, papel, usadas)
            usadas.add(achadas[papel])

    print("[   ] Colunas identificadas:")
    for papel, col in achadas.items():
        print(f"        {papel:15} <- '{col}'")
    return achadas


def perguntar_coluna(df, papel, usadas) -> str:
    if not sys.stdin.isatty():
        raise SystemExit(f"Não consegui identificar a coluna de {NOMES_AMIGAVEIS[papel]}.")
    print(f"\nNão consegui identificar a coluna de {NOMES_AMIGAVEIS[papel]}. Colunas disponíveis:")
    opcoes = [c for c in df.columns if c not in usadas]
    for i, c in enumerate(opcoes, 1):
        print(f"  {i}) {c}")
    while True:
        r = input("Digite o número da coluna correta: ").strip()
        if r.isdigit() and 1 <= int(r) <= len(opcoes):
            return opcoes[int(r) - 1]


def padronizar(df: pd.DataFrame, mapa: dict) -> pd.DataFrame:
    """Cria um DataFrame com nomes e tipos padronizados, independente da planilha original."""
    out = pd.DataFrame()
    out["data"] = para_data(df[mapa["data"]])
    out["produto"] = df[mapa["produto"]].astype("string").str.strip()
    out["produto"] = out["produto"].replace("", pd.NA)
    for papel in ("quantidade", "preco_unitario", "total"):
        if papel in mapa:
            out[papel] = para_numero(df[mapa[papel]])
    return out


# ----------------------------- 2. DUPLICADOS -----------------------------
def remover_duplicados(df):
    antes = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    print(f"[2/8] Duplicados removidos: {antes - len(df)}")
    return df


# ------------------------------ 3. AUSENTES ------------------------------
def tratar_ausentes(df):
    """
    - Sem data ou produto -> linha descartada.
    - Preço ausente -> mediana do preço do mesmo produto.
    - Quantidade ausente -> mediana geral.
    - Total ausente -> quantidade x preço (se ainda assim não der, descarta a linha).
    """
    antes = len(df)
    df = df.dropna(subset=["data", "produto"]).copy()
    descartadas = antes - len(df)
    n_preco = n_qtd = n_total = 0

    if "preco_unitario" in df:
        n_preco = int(df["preco_unitario"].isna().sum())
        df["preco_unitario"] = df["preco_unitario"].fillna(
            df.groupby("produto")["preco_unitario"].transform("median"))
    if "quantidade" in df:
        n_qtd = int(df["quantidade"].isna().sum())
        df["quantidade"] = df["quantidade"].fillna(round(df["quantidade"].median()))
    if "total" in df:
        if {"quantidade", "preco_unitario"} <= set(df.columns):
            calculado = df["quantidade"] * df["preco_unitario"]
            n_total = int(df["total"].isna().sum())
            df["total"] = df["total"].fillna(calculado)
        sem_total = df["total"].isna().sum()
        df = df.dropna(subset=["total"])
        descartadas += int(sem_total)

    print(f"[3/8] Ausentes tratados: {descartadas} linhas descartadas, {n_preco} preços, "
          f"{n_qtd} quantidades e {n_total} totais preenchidos")
    return df.reset_index(drop=True)


# ------------------------------ 4. FATURAMENTO ---------------------------
def calcular_faturamento(df):
    df = df.copy()
    if "total" in df:
        df["faturamento"] = df.pop("total")
    else:
        df["faturamento"] = df["quantidade"] * df["preco_unitario"]
    total = df["faturamento"].sum()
    print(f"[4/8] Faturamento total: R$ {total:,.2f}")
    return df, total


# ------------------------------ 5. TOP PRODUTOS --------------------------
def top_produtos(df, n=TOP_N):
    agg = {"faturamento": ("faturamento", "sum")}
    if "quantidade" in df:
        agg["unidades_vendidas"] = ("quantidade", "sum")
    ranking = df.groupby("produto").agg(**agg).reset_index()
    metrica = "unidades_vendidas" if "quantidade" in df else "faturamento"
    ranking = ranking.sort_values(metrica, ascending=False).head(n).reset_index(drop=True)
    cols = ["produto"] + (["unidades_vendidas"] if "quantidade" in df else []) + ["faturamento"]
    print(f"[5/8] Produto mais vendido ({'unidades' if metrica != 'faturamento' else 'faturamento'}): "
          f"{ranking.loc[0, 'produto']}")
    return ranking[cols], metrica


# ------------------------------ 6. FATURAMENTO MENSAL --------------------
def faturamento_mensal(df):
    mensal = df.groupby(df["data"].dt.to_period("M"))["faturamento"].sum().reset_index()
    mensal["mes"] = mensal["data"].dt.strftime("%Y-%m")
    mensal = mensal[["mes", "faturamento"]]
    melhor = mensal.loc[mensal["faturamento"].idxmax(), "mes"]
    print(f"[6/8] Faturamento mensal calculado (melhor mês: {melhor})")
    return mensal


# ------------------------------ 7. GRÁFICOS ------------------------------
def gerar_graficos(ranking, metrica, mensal, pasta: Path):
    pasta.mkdir(parents=True, exist_ok=True)
    rotulo = "Unidades vendidas" if metrica == "unidades_vendidas" else "Faturamento (R$)"

    fig, ax = plt.subplots(figsize=(8, 5))
    valores = ranking[metrica][::-1]
    ax.barh(ranking["produto"].astype(str)[::-1], valores, color="#2E75B6")
    ax.set_title(f"Top {len(ranking)} Produtos Mais Vendidos")
    ax.set_xlabel(rotulo)
    for i, v in enumerate(valores):
        ax.text(v, i, f" {v:,.0f}", va="center")
    fig.tight_layout()
    g1 = pasta / "top_produtos.png"
    fig.savefig(g1, dpi=120); plt.close(fig)

    fig, ax = plt.subplots(figsize=(9, 5))
    ax.plot(mensal["mes"], mensal["faturamento"], marker="o", color="#C55A11", linewidth=2)
    ax.set_title("Faturamento Mensal")
    ax.set_ylabel("Faturamento (R$)")
    ax.yaxis.set_major_formatter(lambda x, _: f"R$ {x:,.0f}")
    ax.grid(alpha=0.3)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")
    fig.tight_layout()
    g2 = pasta / "faturamento_mensal.png"
    fig.savefig(g2, dpi=120); plt.close(fig)

    print(f"[7/8] Gráficos salvos em '{pasta}/'")
    return [g1, g2]


# ------------------------------ 8. EXPORTAÇÃO ----------------------------
def formatar_aba(ws, moeda_cols=()):
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")
    for col in ws.columns:
        largura = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(largura + 4, 40)
    for letra in moeda_cols:
        for cell in ws[letra][1:]:
            cell.number_format = '"R$" #,##0.00'
    ws.freeze_panes = "A2"


def letra_da_coluna(ws, titulo: str) -> str:
    for cell in ws[1]:
        if cell.value == titulo:
            return cell.column_letter


def exportar_excel(df, ranking, mensal, graficos, resumo, saida: Path):
    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        pd.DataFrame({"Indicador": list(resumo), "Valor": list(resumo.values())}) \
            .to_excel(w, sheet_name="Resumo", index=False)
        ranking.to_excel(w, sheet_name="Top Produtos", index=False)
        mensal.to_excel(w, sheet_name="Faturamento Mensal", index=False)
        df.assign(data=df["data"].dt.date).to_excel(w, sheet_name="Dados Tratados", index=False)

    wb = load_workbook(saida)
    dados = wb["Dados Tratados"]
    fat = letra_da_coluna(dados, "faturamento")

    ws = wb["Resumo"]  # faturamento total vira fórmula: recalcula se os dados mudarem
    ws["B3"] = f"=SUM('Dados Tratados'!{fat}2:{fat}{len(df) + 1})"
    ws["B3"].number_format = ws["B4"].number_format = '"R$" #,##0.00'
    formatar_aba(ws)

    ranking_cols = [letra_da_coluna(wb["Top Produtos"], "faturamento")]
    formatar_aba(wb["Top Produtos"], ranking_cols)
    formatar_aba(wb["Faturamento Mensal"], ["B"])
    moeda = [letra_da_coluna(dados, c) for c in ("preco_unitario", "faturamento") if letra_da_coluna(dados, c)]
    formatar_aba(dados, moeda)

    ws_g = wb.create_sheet("Gráficos")
    ws_g.add_image(XLImage(str(graficos[0])), "A1")
    ws_g.add_image(XLImage(str(graficos[1])), "A28")

    for aba in wb.worksheets:
        for linha in aba.iter_rows(min_row=2):
            for c in linha:
                c.font = Font(name="Arial")
    wb.save(saida)
    print(f"[8/8] Relatório gerado: {saida}")


# ------------------------------ PIPELINE ---------------------------------
def processar(caminho: Path):
    print(f"\n=== {caminho.name} ===")
    bruto = ler_planilha(caminho)
    mapa = detectar_colunas(bruto)
    df = padronizar(bruto, mapa)
    df = remover_duplicados(df)
    df = tratar_ausentes(df)
    df, total = calcular_faturamento(df)
    ranking, metrica = top_produtos(df)
    mensal = faturamento_mensal(df)
    graficos = gerar_graficos(ranking, metrica, mensal, Path("graficos") / caminho.stem)

    resumo = {  # a ordem importa: "Faturamento total" fica na célula B3
        "Total de vendas (registros)": len(df),
        "Faturamento total": total,
        "Ticket médio por venda": df["faturamento"].mean(),
        "Produto mais vendido": ranking.loc[0, "produto"],
        "Melhor mês": mensal.loc[mensal["faturamento"].idxmax(), "mes"],
    }
    exportar_excel(df, ranking, mensal, graficos, resumo, Path(f"relatorio_{caminho.stem}.xlsx"))


def escolher_arquivos() -> list[Path]:
    args = sys.argv[1:]
    if not args:
        try:
            import tkinter as tk
            from tkinter import filedialog
            raiz = tk.Tk(); raiz.withdraw()
            args = list(filedialog.askopenfilenames(
                title="Escolha a(s) planilha(s) de vendas",
                filetypes=[("Planilhas", "*.csv *.xlsx *.xls *.xlsm")]))
        except Exception:
            args = [input("Caminho da planilha ou pasta: ").strip().strip('"')]
    arquivos = []
    for a in args:
        p = Path(a)
        if p.is_dir():
            arquivos += sorted(f for f in p.iterdir() if f.suffix.lower() in EXTENSOES and not f.name.startswith(("~", "relatorio_")))
        elif p.is_file():
            arquivos.append(p)
        else:
            print(f"Arquivo não encontrado: {a}")
    return arquivos


def main():
    arquivos = escolher_arquivos()
    if not arquivos:
        raise SystemExit("Nenhuma planilha selecionada.")
    for arq in arquivos:
        try:
            processar(arq)
        except Exception as e:
            print(f"Erro ao processar {arq.name}: {e}")
    print("\nConcluído!")


if __name__ == "__main__":
    main()

    
            


    


        