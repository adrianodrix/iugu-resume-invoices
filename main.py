#!/usr/bin/env python3
"""
Processador de Faturas Iugu - Contas a Receber

Este script processa arquivos Excel de faturas da Iugu e gera um relatório
consolidado de contas a receber organizadas por mês.

Uso:
    python main.py                  # Usa data atual como corte
    python main.py --data 2026-01-14 # Usa data específica como corte
    python main.py --help           # Mostra ajuda

Para adicionar novas faturas, basta colocar os arquivos .xls/.xlsx
na pasta 'data/input/' e executar este script novamente.
"""

import argparse
import sys
from pathlib import Path
from datetime import datetime

# Adiciona o diretório src ao path
sys.path.insert(0, str(Path(__file__).parent))

from src.processador import ProcessadorFaturas
from src.relatorio import GeradorRelatorio


# Configurações de pastas
PASTA_BASE = Path(__file__).parent
PASTA_INPUT = PASTA_BASE / "data" / "input"
PASTA_OUTPUT = PASTA_BASE / "output"


def parse_args():
    """Processa argumentos da linha de comando."""
    parser = argparse.ArgumentParser(
        description="Processa faturas Iugu e gera relatório de contas a receber.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemplos:
  python main.py                      Processa com data atual
  python main.py --data 2026-01-14    Processa com data específica
  python main.py --sem-detalhes       Gera Excel sem aba de detalhamento
        """
    )

    parser.add_argument(
        "--data", "-d",
        type=str,
        default=None,
        help="Data de corte no formato YYYY-MM-DD (padrão: data atual)"
    )

    parser.add_argument(
        "--output", "-o",
        type=str,
        default=None,
        help="Nome do arquivo de saída (padrão: A_Receber_Por_Mes_YYYYMMDD.xlsx)"
    )

    parser.add_argument(
        "--sem-detalhes",
        action="store_true",
        help="Não incluir aba de detalhamento no Excel"
    )

    parser.add_argument(
        "--silencioso", "-s",
        action="store_true",
        help="Modo silencioso, sem output no terminal"
    )

    return parser.parse_args()


def validar_data(data_str: str) -> datetime:
    """Valida e converte string de data."""
    try:
        return datetime.strptime(data_str, "%Y-%m-%d")
    except ValueError:
        print(f"Erro: Data inválida '{data_str}'. Use o formato YYYY-MM-DD")
        sys.exit(1)


def main():
    """Função principal."""
    args = parse_args()

    # Determinar data de corte
    if args.data:
        data_corte = validar_data(args.data)
    else:
        data_corte = datetime.now()

    # Verificar pasta de input
    if not PASTA_INPUT.exists():
        PASTA_INPUT.mkdir(parents=True, exist_ok=True)
        print(f"Pasta de input criada: {PASTA_INPUT}")
        print("Coloque os arquivos Excel (.xls/.xlsx) nesta pasta e execute novamente.")
        sys.exit(0)

    # Criar pasta de output se não existir
    PASTA_OUTPUT.mkdir(parents=True, exist_ok=True)

    if not args.silencioso:
        print("\n" + "=" * 55)
        print("  PROCESSADOR DE FATURAS IUGU")
        print("=" * 55)
        print(f"  Data de corte: {data_corte.strftime('%d/%m/%Y')}")
        print(f"  Pasta input:   {PASTA_INPUT}")
        print(f"  Pasta output:  {PASTA_OUTPUT}")
        print("=" * 55 + "\n")

    # Processar faturas
    processador = ProcessadorFaturas(PASTA_INPUT)

    if not args.silencioso:
        print("Carregando arquivos...")

    qtd_arquivos = processador.carregar_arquivos()

    if qtd_arquivos == 0:
        print("\nNenhum arquivo válido encontrado!")
        if processador.erros:
            print("\nErros encontrados:")
            for erro in processador.erros:
                print(f"  - {erro}")
        print(f"\nColoque os arquivos Excel na pasta: {PASTA_INPUT}")
        sys.exit(1)

    if not args.silencioso:
        print(f"  {qtd_arquivos} arquivo(s) carregado(s)")
        for nome in processador.arquivos_processados:
            print(f"    - {nome}")

    # Expandir parcelas
    if not args.silencioso:
        print("\nProcessando parcelas...")

    processador.expandir_parcelas()
    df_futuras = processador.filtrar_parcelas_futuras(data_corte)

    stats = processador.obter_estatisticas()

    if not args.silencioso:
        print(f"  {stats['total_faturas']:,} faturas únicas")
        print(f"  {stats['total_parcelas']:,} parcelas totais")
        print(f"  {len(df_futuras):,} parcelas a receber (após {data_corte.strftime('%d/%m/%Y')})")

    # Gerar relatório
    gerador = GeradorRelatorio(df_futuras)

    # Definir nome do arquivo de saída
    if args.output:
        nome_arquivo = args.output
        if not nome_arquivo.endswith('.xlsx'):
            nome_arquivo += '.xlsx'
    else:
        nome_arquivo = f"A_Receber_Por_Mes_{data_corte.strftime('%Y%m%d')}.xlsx"

    caminho_saida = PASTA_OUTPUT / nome_arquivo

    if not args.silencioso:
        print(f"\nGerando relatório...")

    caminho_gerado = gerador.gerar_excel(
        caminho_saida,
        incluir_detalhes=not args.sem_detalhes
    )

    if not args.silencioso:
        gerador.imprimir_resumo()
        print(f"Arquivo gerado: {caminho_gerado}")
        print(f"\nTotal a receber: R$ {gerador.obter_total_a_receber():,.2f}")
        print(f"Total de parcelas: {gerador.obter_total_parcelas():,}")

    # Mostrar erros se houver
    if processador.erros and not args.silencioso:
        print("\nAvisos:")
        for erro in processador.erros:
            print(f"  - {erro}")

    print("\nProcessamento concluído!")


if __name__ == "__main__":
    main()
