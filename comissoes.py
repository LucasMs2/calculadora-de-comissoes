import pandas as pd
import os
import glob
from datetime import datetime, timedelta

# --- Configurações da Análise de Vendas ---
NOME_COLUNA_DATA_VENDAS = "Data da venda"
FORMATO_DATA_VENDAS = "%d/%m/%Y %H:%M"
HORA_CORTE_OPERACIONAL_VENDAS = "03:00:00"


def calcular_vendas_diarias(lista_de_caminhos, data_inicio_periodo, data_fim_periodo):
    """
    MODIFICADO: Agora busca arquivos de vendas em uma LISTA de pastas.
    """
    arquivos_vendas = []
    for caminho_pasta in lista_de_caminhos:
        if not os.path.isdir(caminho_pasta):
            print(f"AVISO: Diretório de vendas não encontrado: '{caminho_pasta}'. Pulando.")
            continue
        padrao_glob = os.path.join(caminho_pasta, "Vendas por período*")
        arquivos_vendas.extend(glob.glob(padrao_glob + ".xlsx"))
        arquivos_vendas.extend(glob.glob(padrao_glob + ".csv"))

    if not arquivos_vendas:
        print(f"ERRO: Nenhum arquivo 'Vendas por periodo*' encontrado nos diretórios fornecidos.")
        return None

    lista_dfs = []
    for arq in arquivos_vendas:
        try:
            df = pd.read_excel(arq) if arq.endswith('.xlsx') else pd.read_csv(arq)
            if "Está cancelado" in df.columns and "Esta cancelado" not in df.columns:
                df.rename(columns={"Está cancelado": "Esta cancelado"}, inplace=True)

            df[NOME_COLUNA_DATA_VENDAS] = pd.to_datetime(df[NOME_COLUNA_DATA_VENDAS], format=FORMATO_DATA_VENDAS,
                                                         errors='coerce')
            df['Total taxa de serviço'] = pd.to_numeric(df['Total taxa de serviço'], errors='coerce')
            df.dropna(subset=[NOME_COLUNA_DATA_VENDAS, 'Total taxa de serviço'], inplace=True)

            hora_corte = pd.to_datetime(HORA_CORTE_OPERACIONAL_VENDAS, format='%H:%M:%S').time()
            indices_ajuste = df[df[NOME_COLUNA_DATA_VENDAS].dt.time < hora_corte].index
            df.loc[indices_ajuste, NOME_COLUNA_DATA_VENDAS] -= pd.Timedelta(days=1)

            df_filtrado = df[(df['Pedido'].astype(str).str.strip().str.upper() == 'SALÃO') & (
                        df['Esta cancelado'].astype(str).str.strip().str.upper() == 'N')]
            if not df_filtrado.empty:
                lista_dfs.append(df_filtrado)
        except Exception as e:
            print(f"AVISO em comissoes.py: Falha ao processar '{os.path.basename(arq)}': {e}")

    if not lista_dfs:
        print("ERRO: Nenhum dado de venda pôde ser processado.")
        return None

    df_vendas_consolidado = pd.concat(lista_dfs, ignore_index=True)
    df_vendas_consolidado['DataOp'] = df_vendas_consolidado[NOME_COLUNA_DATA_VENDAS].dt.normalize()
    vendas_diarias = df_vendas_consolidado.groupby('DataOp')['Total taxa de serviço'].sum()
    vendas_diarias.index = pd.to_datetime(vendas_diarias.index)

    # Filtra o resultado final pelo período correto
    return vendas_diarias.loc[data_inicio_periodo:data_fim_periodo]