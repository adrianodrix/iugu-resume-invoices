"""
Módulo de geração de relatórios Excel.
Responsável por criar os relatórios de contas a receber.
"""

import pandas as pd
from pathlib import Path
from datetime import datetime
from typing import Optional


class GeradorRelatorio:
    """Gera relatórios Excel de contas a receber."""

    def __init__(self, df_parcelas: pd.DataFrame):
        """
        Inicializa o gerador de relatórios.

        Args:
            df_parcelas: DataFrame com as parcelas expandidas.
        """
        self.df_parcelas = df_parcelas

    def _criar_resumo_por_mes(self) -> pd.DataFrame:
        """Cria resumo agrupado por mês."""
        if self.df_parcelas.empty:
            return pd.DataFrame(columns=['Mês/Ano', 'Total a Receber (R$)', 'Quantidade de Parcelas'])

        resumo = self.df_parcelas.groupby('mes_ano').agg({
            'valor_parcela': 'sum',
            'codigo_fatura': 'count'
        }).reset_index()

        resumo.columns = ['Mês/Ano', 'Total a Receber (R$)', 'Quantidade de Parcelas']
        resumo['Mês/Ano'] = resumo['Mês/Ano'].astype(str)

        # Adicionar linha de total
        total_row = pd.DataFrame({
            'Mês/Ano': ['TOTAL'],
            'Total a Receber (R$)': [resumo['Total a Receber (R$)'].sum()],
            'Quantidade de Parcelas': [resumo['Quantidade de Parcelas'].sum()]
        })

        return pd.concat([resumo, total_row], ignore_index=True)

    def _criar_detalhamento(self) -> pd.DataFrame:
        """Cria detalhamento de todas as parcelas."""
        if self.df_parcelas.empty:
            return pd.DataFrame()

        df = self.df_parcelas.sort_values(['data_liberacao', 'cliente']).copy()
        df['mes_liberacao'] = df['mes_ano'].astype(str)

        colunas_ordenadas = [
            'mes_liberacao', 'data_liberacao', 'cliente', 'cnpj_cpf', 'email',
            'parcela', 'total_parcelas', 'valor_parcela', 'total_fatura',
            'data_pagamento', 'adquirente', 'codigo_fatura'
        ]

        colunas_renomeadas = {
            'mes_liberacao': 'Mês Liberação',
            'data_liberacao': 'Data Liberação',
            'cliente': 'Cliente',
            'cnpj_cpf': 'CNPJ/CPF',
            'email': 'E-mail',
            'parcela': 'Parcela',
            'total_parcelas': 'Total Parcelas',
            'valor_parcela': 'Valor Parcela (R$)',
            'total_fatura': 'Total Fatura (R$)',
            'data_pagamento': 'Data Pagamento',
            'adquirente': 'Adquirente',
            'codigo_fatura': 'Código Fatura'
        }

        return df[colunas_ordenadas].rename(columns=colunas_renomeadas)

    def _criar_resumo_por_cliente(self) -> pd.DataFrame:
        """Cria resumo agrupado por cliente."""
        if self.df_parcelas.empty:
            return pd.DataFrame(columns=['Cliente', 'CNPJ/CPF', 'Total a Receber (R$)', 'Quantidade de Parcelas'])

        resumo = self.df_parcelas.groupby(['cliente', 'cnpj_cpf']).agg({
            'valor_parcela': 'sum',
            'codigo_fatura': 'count'
        }).reset_index()

        resumo.columns = ['Cliente', 'CNPJ/CPF', 'Total a Receber (R$)', 'Quantidade de Parcelas']

        return resumo.sort_values('Total a Receber (R$)', ascending=False)

    def gerar_excel(self, caminho_saida: Path, incluir_detalhes: bool = True) -> Path:
        """
        Gera o arquivo Excel com o relatório.

        Args:
            caminho_saida: Caminho completo do arquivo de saída.
            incluir_detalhes: Se True, inclui aba de detalhamento.

        Returns:
            Caminho do arquivo gerado.
        """
        caminho_saida = Path(caminho_saida)
        caminho_saida.parent.mkdir(parents=True, exist_ok=True)

        with pd.ExcelWriter(caminho_saida, engine='openpyxl') as writer:
            # Aba 1: Resumo por Mês
            resumo_mes = self._criar_resumo_por_mes()
            resumo_mes.to_excel(writer, sheet_name='Resumo por Mês', index=False)

            # Aba 2: Detalhamento (opcional)
            if incluir_detalhes:
                detalhamento = self._criar_detalhamento()
                if not detalhamento.empty:
                    detalhamento.to_excel(writer, sheet_name='Detalhamento', index=False)

            # Aba 3: Resumo por Cliente
            resumo_cliente = self._criar_resumo_por_cliente()
            if not resumo_cliente.empty:
                resumo_cliente.to_excel(writer, sheet_name='Resumo por Cliente', index=False)

        return caminho_saida

    def imprimir_resumo(self) -> None:
        """Imprime o resumo no terminal."""
        resumo = self._criar_resumo_por_mes()

        print("\n" + "=" * 55)
        print("  CONTAS A RECEBER - RESUMO POR MÊS")
        print("=" * 55)

        for _, row in resumo.iterrows():
            mes = row['Mês/Ano']
            valor = row['Total a Receber (R$)']
            qtd = int(row['Quantidade de Parcelas'])

            if mes == 'TOTAL':
                print("-" * 55)

            print(f"  {mes:>10}:  R$ {valor:>12,.2f}  ({qtd:,} parcelas)")

        print("=" * 55 + "\n")

    def obter_total_a_receber(self) -> float:
        """Retorna o valor total a receber."""
        if self.df_parcelas.empty:
            return 0.0
        return self.df_parcelas['valor_parcela'].sum()

    def obter_total_parcelas(self) -> int:
        """Retorna o número total de parcelas."""
        return len(self.df_parcelas)
