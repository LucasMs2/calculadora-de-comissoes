import pandas as pd
import os
import glob

ABA_DESCONTOS = "Descontos e vales"
# --- CORREÇÃO: Nomes das colunas exatamente como na sua planilha de referência ---
COLUNAS_DESCONTOS = ['Funcionario', 'CONSUMO', 'ADIANTAMENTO', 'DESCONTO']


def obter_descontos_detalhados(caminho_pasta_mes):
    """
    Lê a aba de descontos e retorna um DataFrame com os valores detalhados.
    """
    padrao_busca = os.path.join(caminho_pasta_mes, "Descontos e vales*.xlsx")
    arquivos_encontrados = glob.glob(padrao_busca)

    if not arquivos_encontrados:
        print(f"AVISO: Nenhum arquivo 'Descontos e vales*.xlsx' encontrado em '{caminho_pasta_mes}'.")
        return pd.DataFrame(columns=COLUNAS_DESCONTOS[1:]).set_index(pd.Index([], name='Funcionario'))

    caminho_arquivo_descontos = arquivos_encontrados[0]

    try:
        df = pd.read_excel(caminho_arquivo_descontos, sheet_name=ABA_DESCONTOS, engine='openpyxl')

        for col in COLUNAS_DESCONTOS:
            if col not in df.columns:
                print(
                    f"AVISO em descontos.py: Coluna '{col}' não encontrada na aba '{ABA_DESCONTOS}'. Será considerada como 0.")
                df[col] = 0

        df = df[COLUNAS_DESCONTOS].copy()
        df.dropna(subset=['Funcionario'], inplace=True)

        for col in ['CONSUMO', 'ADIANTAMENTO', 'DESCONTO']:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

        df['Funcionario'] = df['Funcionario'].str.strip()
        df.set_index('Funcionario', inplace=True)

        return df

    except Exception as e:
        print(f"AVISO: Falha ao processar '{os.path.basename(caminho_arquivo_descontos)}': {e}")
        return pd.DataFrame(columns=COLUNAS_DESCONTOS[1:]).set_index(pd.Index([], name='Funcionario'))