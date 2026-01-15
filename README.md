# Processador de Faturas Iugu - Contas a Receber

Sistema para processar relatórios de faturas exportados da Iugu e gerar relatórios consolidados de contas a receber organizados por mês.

## Funcionalidades

- Processa múltiplos arquivos Excel (.xls e .xlsx)
- Expande faturas parceladas em parcelas individuais
- Calcula valores a receber baseado nas datas de liberação
- Gera relatório Excel com 3 abas:
  - **Resumo por Mês**: Visão consolidada dos valores a receber
  - **Detalhamento**: Todas as parcelas individuais
  - **Resumo por Cliente**: Total a receber por cliente

## Estrutura do Projeto

```
iugu/
├── main.py              # Script principal
├── requirements.txt     # Dependências Python
├── README.md            # Esta documentação
├── src/                 # Código fonte
│   ├── __init__.py
│   ├── processador.py   # Lógica de processamento
│   └── relatorio.py     # Geração de relatórios
├── data/
│   └── input/           # Coloque os arquivos Excel aqui
└── output/              # Relatórios gerados
```

## Instalação

### 1. Instalar dependências

```bash
pip install -r requirements.txt
```

### 2. Preparar arquivos

Coloque os arquivos Excel exportados da Iugu na pasta `data/input/`.

Os arquivos devem conter as colunas:
- Código
- Nome
- E-mail
- CPF/CNPJ
- Total
- Parcelas
- Data do pagamento
- Data prevista de liberação 1 até 12
- Adquirente

## Como Usar

### Uso básico

```bash
python main.py
```

Isso irá:
1. Ler todos os arquivos Excel da pasta `data/input/`
2. Processar as faturas e expandir as parcelas
3. Filtrar parcelas a partir da data atual
4. Gerar o relatório em `output/A_Receber_Por_Mes_YYYYMMDD.xlsx`

### Especificar data de corte

Para considerar parcelas a partir de uma data específica:

```bash
python main.py --data 2026-01-14
```

### Especificar nome do arquivo de saída

```bash
python main.py --output meu_relatorio.xlsx
```

### Gerar sem aba de detalhamento

Para arquivos menores, sem a aba de detalhamento:

```bash
python main.py --sem-detalhes
```

### Modo silencioso

Para execução em scripts, sem output no terminal:

```bash
python main.py --silencioso
```

### Todas as opções

```bash
python main.py --help
```

## Adicionando Novos Relatórios

Para processar novos relatórios da Iugu:

1. Exporte os relatórios de faturas na Iugu
2. Copie os arquivos para `data/input/`
3. Execute `python main.py`

O sistema automaticamente:
- Detecta todos os arquivos Excel na pasta
- Remove duplicatas (baseado no código da fatura)
- Gera o relatório atualizado

## Saída do Relatório

### Aba "Resumo por Mês"

| Mês/Ano | Total a Receber (R$) | Quantidade de Parcelas |
|---------|---------------------|------------------------|
| 2026-01 | 121.637,84 | 1.055 |
| 2026-02 | 166.863,17 | 1.464 |
| ... | ... | ... |
| TOTAL | 1.011.963,65 | 9.506 |

### Aba "Detalhamento"

Contém todas as parcelas individuais com:
- Mês de liberação
- Data de liberação
- Cliente
- CNPJ/CPF
- E-mail
- Número da parcela
- Valor da parcela
- Adquirente (Cielo, Getnet, etc.)

### Aba "Resumo por Cliente"

Total a receber agrupado por cliente, ordenado do maior para o menor valor.

## Observações

- As datas de liberação são definidas pela adquirente de cartão (Cielo/Getnet)
- Apenas faturas com status "Paga" possuem datas de liberação
- O valor de cada parcela é calculado como: Total da Fatura / Número de Parcelas

## Requisitos

- Python 3.8+
- pandas
- openpyxl
- xlrd
