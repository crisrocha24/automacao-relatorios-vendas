
import pandas as pd
import os

from pathlib import Path
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ==========================================
# CONFIGURACOES DO PROJETO
# ==========================================

PASTA_PROJETO = Path(__file__).resolve().parent

ARQUIVO_DADOS = PASTA_PROJETO / "dados" / "vendas.csv"

PASTA_RELATORIOS = PASTA_PROJETO / "relatorios"

ARQUIVO_RELATORIO = PASTA_RELATORIOS / "relatorio_vendas.xlsx"


# ==========================================
# FORMATACAO DO EXCEL
# ==========================================

def formatar_planilha(planilha):

    # Formatar cabecalho
    for celula in planilha[1]:

        celula.fill = PatternFill(
            fill_type="solid",
            fgColor="354B38"
        )

        celula.font = Font(
            color="FFFFFF",
            bold=True
        )

        celula.alignment = Alignment(
            horizontal="center"
        )

    # Ajustar largura das colunas
    for coluna in planilha.columns:

        maior_tamanho = 0

        letra_coluna = get_column_letter(
            coluna[0].column
        )

        for celula in coluna:

            if celula.value is not None:

                maior_tamanho = max(
                    maior_tamanho,
                    len(str(celula.value))
                )

        planilha.column_dimensions[
            letra_coluna
        ].width = maior_tamanho + 4

    # Ativar filtros
    planilha.auto_filter.ref = planilha.dimensions

    # Congelar primeira linha
    planilha.freeze_panes = "A2"


# ==========================================
# INICIAR AUTOMACAO
# ==========================================

print("=" * 45)
print("       AUTOMATIZADOR DE RELATORIOS")
print("=" * 45)


# ==========================================
# LEITURA DOS DADOS
# ==========================================

dados = pd.read_csv(ARQUIVO_DADOS)

# Calcular faturamento de cada venda
dados["faturamento"] = (
    dados["quantidade"] * dados["valor_unitario"]
)

print("\nDADOS DAS VENDAS:")
print(dados)


# ==========================================
# FATURAMENTO TOTAL
# ==========================================

total_vendas = dados["faturamento"].sum()

quantidade_vendas = len(dados)

unidades_vendidas = dados["quantidade"].sum()

print("\n=== RESUMO GERAL ===")

print(f"Faturamento total: R$ {total_vendas:,.2f}")
print(f"Quantidade de vendas: {quantidade_vendas}")
print(f"Unidades vendidas: {unidades_vendidas}")


# ==========================================
# RANKING DE PRODUTOS
# ==========================================

ranking_produtos = (
    dados.groupby("produto")["quantidade"]
    .sum()
    .sort_values(ascending=False)
)

print("\n=== PRODUTOS MAIS VENDIDOS ===")
print(ranking_produtos)


# ==========================================
# FATURAMENTO POR PRODUTO
# ==========================================

faturamento_produtos = (
    dados.groupby("produto")["faturamento"]
    .sum()
    .sort_values(ascending=False)
)

print("\n=== FATURAMENTO POR PRODUTO ===")
print(faturamento_produtos)


# ==========================================
# DESEMPENHO DOS VENDEDORES
# ==========================================

faturamento_vendedores = (
    dados.groupby("vendedor")["faturamento"]
    .sum()
    .sort_values(ascending=False)
)

print("\n=== DESEMPENHO DOS VENDEDORES ===")
print(faturamento_vendedores)


# ==========================================
# PREPARAR RESUMO PARA O EXCEL
# ==========================================

resumo = pd.DataFrame({

    "Indicador": [
        "Faturamento total",
        "Quantidade de vendas",
        "Unidades vendidas"
    ],

    "Resultado": [
        total_vendas,
        quantidade_vendas,
        unidades_vendidas
    ]

})


# ==========================================
# PREPARAR RELATORIO DE PRODUTOS
# ==========================================

relatorio_produtos = pd.DataFrame({

    "Quantidade vendida": ranking_produtos,

    "Faturamento": faturamento_produtos

})


# ==========================================
# PREPARAR RELATORIO DE VENDEDORES
# ==========================================

relatorio_vendedores = faturamento_vendedores.to_frame(
    name="Faturamento"
)


# ==========================================
# GERAR RELATORIO EXCEL
# ==========================================

# Criar pasta automaticamente
PASTA_RELATORIOS.mkdir(
    parents=True,
    exist_ok=True
)


with pd.ExcelWriter(
    ARQUIVO_RELATORIO,
    engine="openpyxl"
) as escritor:

    # Aba Resumo
    resumo.to_excel(
        escritor,
        sheet_name="Resumo",
        index=False
    )

    # Aba Vendas
    dados.to_excel(
        escritor,
        sheet_name="Vendas",
        index=False
    )

    # Aba Produtos
    relatorio_produtos.to_excel(
        escritor,
        sheet_name="Produtos"
    )

    # Aba Vendedores
    relatorio_vendedores.to_excel(
        escritor,
        sheet_name="Vendedores"
    )

    # Formatar todas as abas
    for planilha in escritor.book.worksheets:

        formatar_planilha(planilha)

    # Formatar valores monetarios
    formatos_monetarios = {
        "Resumo": ["B2"],
        "Vendas": ["G"],
        "Produtos": ["C"],
        "Vendedores": ["B"]
    }

    for nome_aba, colunas in formatos_monetarios.items():

        planilha = escritor.book[nome_aba]

        for coluna in colunas:

            if coluna.isalpha():

                for linha in range(2, planilha.max_row + 1):

                    planilha[f"{coluna}{linha}"].number_format = (
                        '"R$" #,##0.00'
                    )

            else:

                planilha[coluna].number_format = (
                    '"R$" #,##0.00'
                )


# ==========================================
# FINALIZACAO
# ==========================================

print("\n" + "=" * 45)

print("RELATORIO EXCEL GERADO COM SUCESSO!")

print(f"Arquivo salvo em: {ARQUIVO_RELATORIO}")

print("=" * 45)
