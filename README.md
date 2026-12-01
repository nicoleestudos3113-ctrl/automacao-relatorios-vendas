# Automação Inteligente de Relatórios de Vendas

Script em Python que transforma **qualquer planilha de vendas** (CSV ou Excel) em um relatório Excel pronto, com indicadores e gráficos. Não depende de nomes de colunas fixos: ele descobre sozinho o que é data, produto, quantidade, preço e total.

## O que ele faz
1. Lê CSV/Excel (detecta separador `,` `;` e encoding automaticamente)
2. Identifica as colunas automaticamente (português ou inglês: `Qtde`, `Quantity`, `Valor Total`, `Revenue`...)
3. Remove registros duplicados
4. Trata valores ausentes
5. Calcula o faturamento total
6. Identifica os produtos mais vendidos
7. Calcula o faturamento por mês
8. Gera gráficos e exporta tudo para `relatorio_<nome_da_planilha>.xlsx`

## Como executar
```bash
pip install -r requirements.txt

python automacao_vendas.py                    # abre uma janela para escolher o arquivo
python automacao_vendas.py planilha.xlsx      # um arquivo
python automacao_vendas.py a.csv b.xlsx       # vários arquivos
python automacao_vendas.py minha_pasta        # todas as planilhas da pasta
```
Para testar: `python gerar_dados_exemplo.py` cria duas planilhas com estruturas diferentes.

## Requisitos mínimos da planilha
Uma coluna de **data**, uma de **produto** e **ou** uma de valor total **ou** quantidade + preço unitário. Se alguma coluna não for reconhecida, o programa mostra a lista e pergunta qual é.

## Regras de tratamento de dados
- Sem data ou produto: linha descartada
- Preço ausente: mediana do preço do mesmo produto
- Quantidade ausente: mediana geral
- Total ausente: quantidade × preço

## Saída
Abas: Resumo, Top Produtos, Faturamento Mensal, Dados Tratados, Gráficos

## Tecnologias
Python, pandas, matplotlib, openpyxl

# Autor 
Nome: Nicole S. Damaceno Linkedln: https://www.linkedin.com/in/nicole-s-damaceno-182886363/
