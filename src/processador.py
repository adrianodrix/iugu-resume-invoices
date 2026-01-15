"""
Módulo de processamento de faturas Iugu.
Responsável por ler arquivos Excel e expandir as parcelas.
"""

import pandas as pd
from pathlib import Path
from typing import List, Optional
from datetime import datetime
import warnings

warnings.filterwarnings('ignore', category=FutureWarning)


class ProcessadorFaturas:
    """Processa arquivos de faturas Iugu e expande parcelas de cartão."""

    COLUNAS_OBRIGATORIAS = [
        'Código', 'Nome', 'E-mail', 'CPF/CNPJ', 'Total',
        'Parcelas', 'Data do pagamento', 'Adquirente'
    ]

    EXTENSOES_VALIDAS = ['.xls', '.xlsx']

    def __init__(self, pasta_input: Path):
        """
        Inicializa o processador.

        Args:
            pasta_input: Caminho da pasta contendo os arquivos Excel.
        """
        self.pasta_input = Path(pasta_input)
        self.df_faturas: Optional[pd.DataFrame] = None
        self.df_parcelas: Optional[pd.DataFrame] = None
        self.arquivos_processados: List[str] = []
        self.erros: List[str] = []

    def listar_arquivos(self) -> List[Path]:
        """Lista todos os arquivos Excel válidos na pasta de input."""
        arquivos = []
        for ext in self.EXTENSOES_VALIDAS:
            arquivos.extend(self.pasta_input.glob(f'*{ext}'))
        return sorted(arquivos)

    def _validar_colunas(self, df: pd.DataFrame, arquivo: str) -> bool:
        """Verifica se o arquivo tem as colunas obrigatórias."""
        colunas_faltando = set(self.COLUNAS_OBRIGATORIAS) - set(df.columns)
        if colunas_faltando:
            self.erros.append(
                f"Arquivo '{arquivo}' não tem as colunas: {colunas_faltando}"
            )
            return False
        return True

    def carregar_arquivos(self) -> int:
        """
        Carrega todos os arquivos Excel da pasta de input.

        Returns:
            Número de arquivos carregados com sucesso.
        """
        arquivos = self.listar_arquivos()

        if not arquivos:
            self.erros.append(f"Nenhum arquivo Excel encontrado em: {self.pasta_input}")
            return 0

        dfs = []

        for arquivo in arquivos:
            try:
                df = pd.read_excel(arquivo)

                if not self._validar_colunas(df, arquivo.name):
                    continue

                dfs.append(df)
                self.arquivos_processados.append(arquivo.name)

            except Exception as e:
                self.erros.append(f"Erro ao ler '{arquivo.name}': {str(e)}")

        if dfs:
            self.df_faturas = pd.concat(dfs, ignore_index=True)
            self.df_faturas = self.df_faturas.drop_duplicates(subset=['Código'])

        return len(self.arquivos_processados)

    def expandir_parcelas(self, data_corte: Optional[datetime] = None) -> pd.DataFrame:
        """
        Expande as faturas em parcelas individuais.

        Args:
            data_corte: Data mínima para considerar parcelas.
                       Se None, usa a data atual.

        Returns:
            DataFrame com todas as parcelas expandidas.
        """
        if self.df_faturas is None:
            raise ValueError("Nenhuma fatura carregada. Execute carregar_arquivos() primeiro.")

        if data_corte is None:
            data_corte = pd.Timestamp.now().normalize()
        else:
            data_corte = pd.Timestamp(data_corte)

        parcelas_list = []

        for _, row in self.df_faturas.iterrows():
            total = row['Total']
            num_parcelas = int(row['Parcelas'])
            valor_parcela = total / num_parcelas

            for i in range(num_parcelas):
                col_name = f'Data prevista de liberação {i+1}'

                if col_name not in row or pd.isna(row[col_name]):
                    continue

                data_liberacao = pd.Timestamp(row[col_name])

                parcelas_list.append({
                    'codigo_fatura': row['Código'],
                    'cliente': row['Nome'],
                    'email': row['E-mail'],
                    'cnpj_cpf': row['CPF/CNPJ'],
                    'total_fatura': total,
                    'parcela': i + 1,
                    'total_parcelas': num_parcelas,
                    'valor_parcela': round(valor_parcela, 2),
                    'data_liberacao': data_liberacao,
                    'data_pagamento': row['Data do pagamento'],
                    'adquirente': row['Adquirente']
                })

        self.df_parcelas = pd.DataFrame(parcelas_list)

        if not self.df_parcelas.empty:
            self.df_parcelas['data_liberacao'] = pd.to_datetime(
                self.df_parcelas['data_liberacao']
            )
            self.df_parcelas['mes_ano'] = self.df_parcelas['data_liberacao'].dt.to_period('M')

        return self.df_parcelas

    def filtrar_parcelas_futuras(self, data_corte: Optional[datetime] = None) -> pd.DataFrame:
        """
        Filtra apenas parcelas com data de liberação futura.

        Args:
            data_corte: Data mínima para filtrar. Se None, usa data atual.

        Returns:
            DataFrame com parcelas futuras.
        """
        if self.df_parcelas is None:
            raise ValueError("Nenhuma parcela processada. Execute expandir_parcelas() primeiro.")

        if data_corte is None:
            data_corte = pd.Timestamp.now().normalize()
        else:
            data_corte = pd.Timestamp(data_corte)

        return self.df_parcelas[self.df_parcelas['data_liberacao'] >= data_corte].copy()

    def obter_estatisticas(self) -> dict:
        """Retorna estatísticas do processamento."""
        stats = {
            'arquivos_processados': len(self.arquivos_processados),
            'arquivos_nomes': self.arquivos_processados,
            'total_faturas': 0,
            'total_parcelas': 0,
            'erros': self.erros
        }

        if self.df_faturas is not None:
            stats['total_faturas'] = len(self.df_faturas)

        if self.df_parcelas is not None:
            stats['total_parcelas'] = len(self.df_parcelas)

        return stats
