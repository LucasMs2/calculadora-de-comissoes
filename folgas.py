import pandas as pd
import os
from datetime import datetime
import unicodedata

ABAS_PESSOAL = ["Salao", "Cozinha"]
STATUS_PRESENCA = 'P'


def normalizar_nome(nome):
    """Padroniza um nome para comparação (maiúsculas, sem acentos, sem espaços extras)."""
    if not isinstance(nome, str):
        return ""
    nome = nome.strip().upper()
    # Remove acentos e caracteres especiais
    nome = unicodedata.normalize('NFKD', nome).encode('ASCII', 'ignore').decode('utf-8')
    return nome


def obter_presencas_por_funcionario(caminho_arquivo_excel, data_inicio_filtro, data_fim_filtro):
    if not os.path.isfile(caminho_arquivo_excel):
        print(f"AVISO em folgas.py: Arquivo de folgas não encontrado em '{caminho_arquivo_excel}'.")
        return {}

    resultados_finais = {}

    for nome_aba in ABAS_PESSOAL:
        try:
            df = pd.read_excel(caminho_arquivo_excel, sheet_name=nome_aba, engine='openpyxl', header=0)
            df.rename(columns={df.columns[0]: 'Funcionario', df.columns[1]: 'Ativo'}, inplace=True)
            df.dropna(subset=['Funcionario'], inplace=True)

            def normalizar_ativo(valor):
                if isinstance(valor, bool): return valor
                if isinstance(valor, (int, float)): return valor == 1
                return str(valor).strip().upper() in ['VERDADEIRO', 'SIM', 'S', '1']

            if 'Ativo' in df.columns: df['Ativo'] = df['Ativo'].apply(normalizar_ativo)

            colunas_renomeadas = {}
            for col in df.columns[2:]:
                try:
                    date_part_str = str(col).split()[0].strip()
                    mes_dia = pd.to_datetime(date_part_str, format='%d/%m', errors='coerce')
                    if pd.isna(mes_dia):
                        colunas_renomeadas[col] = col
                        continue

                    # Lógica para determinar o ano correto
                    if mes_dia.month >= data_inicio_filtro.month or (
                            data_inicio_filtro.month == 12 and mes_dia.month == 1):
                        ano_correto = data_inicio_filtro.year
                    else:
                        ano_correto = data_fim_filtro.year

                    colunas_renomeadas[col] = mes_dia.replace(year=ano_correto)
                except:
                    colunas_renomeadas[col] = col
            df.rename(columns=colunas_renomeadas, inplace=True)

            for index, row in df.iterrows():
                if not bool(row.get('Ativo', False)): continue

                # --- NOME DO FUNCIONÁRIO AGORA É NORMALIZADO ---
                nome_funcionario = normalizar_nome(row['Funcionario'])

                datas_presente = [d for d, s in row.drop(['Funcionario', 'Ativo']).items() if
                                  isinstance(d, datetime) and str(
                                      s).strip().upper() == STATUS_PRESENCA and data_inicio_filtro <= d <= data_fim_filtro]
                if nome_funcionario not in resultados_finais:
                    resultados_finais[nome_funcionario] = {'setor': nome_aba, 'datas': sorted(datas_presente)}
        except Exception as e:
            print(f"AVISO em folgas.py: Falha ao processar a aba '{nome_aba}': {e}")

    return resultados_finais