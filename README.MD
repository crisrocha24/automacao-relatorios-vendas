# Automação de Relatórios de Vendas

Projeto desenvolvido em Python para automatizar a leitura, análise e geração de relatórios de vendas em Excel.

A aplicação utiliza dados armazenados em CSV, realiza cálculos e análises com Pandas e gera automaticamente uma planilha organizada com indicadores e rankings.

## Objetivo

Praticar conceitos de programação, análise de dados e automação de processos, desenvolvendo uma solução que reduz tarefas manuais e facilita a visualização de resultados comerciais.

## Funcionalidades

- Leitura automática de arquivos CSV.
- Cálculo do faturamento das vendas.
- Identificação do faturamento total.
- Contagem de vendas e unidades comercializadas.
- Ranking de produtos por quantidade vendida.
- Análise de faturamento por produto.
- Análise de desempenho por vendedor.
- Exportação automática de relatórios para Excel.
- Formatação das planilhas para facilitar a leitura.

## Relatório gerado

O arquivo Excel contém as seguintes abas:

| Aba | Conteúdo |
|---|---|
| Resumo | Indicadores gerais das vendas |
| Vendas | Dados detalhados das operações |
| Produtos | Quantidade vendida e faturamento por produto |
| Vendedores | Faturamento por vendedor |

## Tecnologias utilizadas

- Python
- Pandas
- OpenPyXL
- CSV
- Excel
- Git e GitHub

## Estrutura do projeto

```text
automacao-relatorios-vendas/
│
├── dados/
│   └── vendas.csv
│
├── relatorios/
│   └── relatorio_vendas.xlsx
│
├── automacao.py
├── requirements.txt
├── .gitignore
└── README.md
```

## Como executar

**1. Clone o repositório**

```bash
git clone https://github.com/crisrocha24/automacao-relatorios-vendas.git
```
**2. Entre na pasta do projeto**

```bash
cd automacao-relatorios-vendas
```

**3. Crie um ambiente virtual**

```bash
python -m venv venv
```

**4. Ative o ambiente virtual no Windows**

```bash
venv\Scripts\activate
```

**5. Instale as dependências**

```bash
pip install -r requirements.txt
```

**6. Execute a aplicação**

```bash
python automacao.py
```

O relatório será gerado automaticamente na pasta `relatorios`.

## Aprendizados

Durante o desenvolvimento, pratiquei:

- Manipulação e análise de dados com Pandas.
- Leitura e processamento de arquivos CSV.
- Agrupamento e ordenação de informações.
- Geração de arquivos Excel com Python.
- Formatação de planilhas utilizando OpenPyXL.
- Organização de projetos e gerenciamento de dependências.

## Autora

**Cristina Rocha**

Estudante de Ciência da Computação, desenvolvendo projetos práticos em Python, automação, análise de dados e desenvolvimento de software.

[GitHub](https://github.com/crisrocha24) | [LinkedIn](https://www.linkedin.com/in/cristinarocha-dev)
