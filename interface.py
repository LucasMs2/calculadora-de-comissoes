import sys
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import pandas as pd
import os
import locale
import numpy as np
from datetime import datetime, timedelta
from PIL import Image, ImageTk
import unicodedata

try:
    from comissoes import calcular_vendas_diarias
    from folgas import obter_presencas_por_funcionario
    from descontos import obter_descontos_detalhados
except ImportError:
    messagebox.showerror("Erro de Importação",
                         "Módulos (.py) não encontrados. Certifique-se de que todos os 4 arquivos estão na mesma pasta.")
    exit()

# --- Configurações ---
PERCENTUAL_SALAO = 0.49
PERCENTUAL_COZINHA = 0.21
STATUS_MAP = {
    'P': 'Presenças', 'X': 'Faltas (X)', 'DSR': 'Descansos Remunerados (DSR)',
    'ATEST': 'Atestados', 'FÉRIAS': 'Férias'
}
MESES_LIST = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro",
              "Novembro", "Dezembro"]
MESES_MAP = {mes.lower(): i + 1 for i, mes in enumerate(MESES_LIST)}


def normalizar_nome(nome):
    if not isinstance(nome, str): return ""
    nome = nome.strip().upper()
    return unicodedata.normalize('NFKD', nome).encode('ASCII', 'ignore').decode('utf-8')


class RedirecionadorDeTexto:
    def __init__(self, widget_texto):
        self.widget_texto = widget_texto

    def write(self, texto):
        self.widget_texto.config(state=tk.NORMAL)
        self.widget_texto.insert(tk.END, texto)
        self.widget_texto.see(tk.END)
        self.widget_texto.config(state=tk.DISABLED)
        self.widget_texto.update_idletasks()

    def flush(self):
        pass


# --- Funções de Lógica ---
def gerar_relatorio_comissao_dataframe(presencas, vendas, descontos_df):
    contagem_diaria = {}
    for dados in presencas.values():
        for data_presenca in dados['datas']:
            data = data_presenca.replace(hour=0, minute=0, second=0, microsecond=0)
            if data not in contagem_diaria: contagem_diaria[data] = {'Salao': 0, 'Cozinha': 0}
            contagem_diaria[data][dados['setor']] += 1
    df_calculo = vendas.to_frame(name='Vendas').join(pd.DataFrame.from_dict(contagem_diaria, orient='index')).fillna(0)
    df_calculo['Comissao_Ind_Salao'] = (df_calculo['Vendas'] * PERCENTUAL_SALAO / df_calculo['Salao']).where(
        df_calculo['Salao'] > 0, 0)
    df_calculo['Comissao_Ind_Cozinha'] = (df_calculo['Vendas'] * PERCENTUAL_COZINHA / df_calculo['Cozinha']).where(
        df_calculo['Cozinha'] > 0, 0)
    resultados_comissao = {}
    for funcionario, dados in presencas.items():
        comissao_bruta_total = 0.0
        for data_presenca in dados['datas']:
            data_norm = data_presenca.replace(hour=0, minute=0, second=0, microsecond=0)
            if data_norm in df_calculo.index:
                comissao_dia = df_calculo.at[data_norm, 'Comissao_Ind_Salao'] if dados['setor'] == 'Salao' else \
                    df_calculo.at[data_norm, 'Comissao_Ind_Cozinha']
                comissao_bruta_total += np.round(comissao_dia, 2)
        resultados_comissao[funcionario] = comissao_bruta_total

    relatorio_df = pd.DataFrame.from_dict(resultados_comissao, orient='index', columns=['COMISSAO_BRUTA'])
    relatorio_df.index.name = 'Funcionario'
    if relatorio_df.empty: return None

    descontos_df.index = descontos_df.index.map(lambda x: normalizar_nome(str(x)))
    relatorio_df = relatorio_df.join(descontos_df).fillna(0)

    relatorio_df['TOTAL_DESCONTOS'] = relatorio_df['CONSUMO'] + relatorio_df['ADIANTAMENTO'] + relatorio_df['DESCONTO']
    relatorio_df['COMISSAO_FINAL'] = relatorio_df['COMISSAO_BRUTA'] - relatorio_df['TOTAL_DESCONTOS']

    ordem_colunas = ['COMISSAO_BRUTA', 'CONSUMO', 'ADIANTAMENTO', 'DESCONTO', 'TOTAL_DESCONTOS', 'COMISSAO_FINAL']
    return relatorio_df[ordem_colunas].sort_index()


def gerar_relatorio_faltas_texto(caminho_folgas, descontos, data_inicio, data_fim, nome_funcionario):
    nome_funcionario_norm = normalizar_nome(nome_funcionario)
    status_counters = {key: 0 for key in STATUS_MAP}
    outras_ocorrencias = {}
    setor_encontrado = "Não encontrado"
    funcionario_encontrado = False
    nome_completo_encontrado = nome_funcionario

    for nome_aba in ["Salao", "Cozinha"]:
        if funcionario_encontrado: break
        try:
            df = pd.read_excel(caminho_folgas, sheet_name=nome_aba, header=0)
            df.rename(columns={df.columns[0]: 'Funcionario'}, inplace=True)
            nome_original_col_ativo = df.columns[1]

            df['FuncionarioNorm'] = df['Funcionario'].apply(normalizar_nome)
            linha_func_df = df[df['FuncionarioNorm'].str.contains(nome_funcionario_norm, na=False)]

            if not linha_func_df.empty:
                funcionario_encontrado = True
                setor_encontrado = nome_aba
                linha_func = linha_func_df.iloc[0]
                nome_completo_encontrado = linha_func['Funcionario']

                for col_header, status in linha_func.drop(
                        ['Funcionario', 'FuncionarioNorm', nome_original_col_ativo]).items():
                    try:
                        date_part_str = str(col_header).split()[0].strip()
                        mes_dia = pd.to_datetime(date_part_str, format='%d/%m', errors='coerce')
                        if pd.isna(mes_dia): continue

                        if mes_dia.month >= data_inicio.month or (data_inicio.month == 12 and mes_dia.month == 1):
                            ano_correto = data_inicio.year
                        else:
                            ano_correto = data_fim.year
                        data_col = mes_dia.replace(year=ano_correto)
                    except (ValueError, IndexError):
                        continue

                    if data_inicio <= data_col <= data_fim:
                        status_limpo = str(status).strip().upper()
                        if status_limpo in STATUS_MAP:
                            status_counters[status_limpo] += 1
                        elif pd.notna(status) and status_limpo not in ['NAN', '']:
                            outras_ocorrencias[status_limpo] = outras_ocorrencias.get(status_limpo, 0) + 1
        except Exception as e:
            print(f"AVISO: Não foi possível processar a aba '{nome_aba}' para faltas: {e}")

    header = "-" * 20 + f" Relatório de Ocorrências: {nome_completo_encontrado} " + "-" * 20
    relatorio_texto = f"{header}\nSetor: {setor_encontrado}\n"
    if not funcionario_encontrado:
        return f"{header}\nFuncionário '{nome_funcionario}' não encontrado."

    texto_ocorrencias = ""
    for status_code, status_name in STATUS_MAP.items():
        count = status_counters[status_code]
        if count > 0:
            unidade = "dia" if count == 1 else "dias"
            texto_ocorrencias += f"- {status_name}: {count} {unidade}\n"

    if outras_ocorrencias:
        texto_ocorrencias += "- Outras Ocorrências:\n"
        for motivo, count in outras_ocorrencias.items():
            unidade = "dia" if count == 1 else "dias"
            texto_ocorrencias += f"  - {motivo}: {count} {unidade}\n"

    if not texto_ocorrencias:
        texto_ocorrencias = "Nenhuma ocorrência registrada no período.\n"

    desconto_total = descontos.get(normalizar_nome(nome_completo_encontrado), 0.0)
    relatorio_texto += f"{texto_ocorrencias}\n- Total em Descontos/Vales: {locale.currency(desconto_total, grouping=True, symbol='R$')}"
    return relatorio_texto


def gerar_relatorio_rastreio_texto(nome_funcionario, presencas, vendas):
    nome_funcionario_norm = normalizar_nome(nome_funcionario)
    found_key = None
    for key in presencas.keys():
        if nome_funcionario_norm in key:
            found_key = key
            break

    if not found_key:
        return f"Funcionário '{nome_funcionario}' não encontrado na lista de presenças ou está inativo."

    contagem_diaria = {}
    for dados in presencas.values():
        for data_presenca in dados['datas']:
            data = data_presenca.replace(hour=0, minute=0, second=0, microsecond=0)
            if data not in contagem_diaria: contagem_diaria[data] = {'Salao': 0, 'Cozinha': 0}
            contagem_diaria[data][dados['setor']] += 1
    df_calculo = vendas.to_frame(name='Vendas').join(pd.DataFrame.from_dict(contagem_diaria, orient='index')).fillna(0)
    df_calculo['Comissao_Ind_Salao'] = (df_calculo['Vendas'] * PERCENTUAL_SALAO / df_calculo['Salao']).where(
        df_calculo['Salao'] > 0, 0)
    df_calculo['Comissao_Ind_Cozinha'] = (df_calculo['Vendas'] * PERCENTUAL_COZINHA / df_calculo['Cozinha']).where(
        df_calculo['Cozinha'] > 0, 0)

    header = "-" * 20 + f" RASTREAMENTO DE COMISSÃO: {found_key} " + "-" * 20
    tabela = f"\n{'Data':<12} | {'Comissão do Dia':>18} | {'Total Acumulado':>18}\n" + "-" * 52
    comissao_bruta_total = 0.0
    dados_funcionario = presencas[found_key]
    for data_presenca in sorted(dados_funcionario['datas']):
        data_norm = data_presenca.replace(hour=0, minute=0, second=0, microsecond=0)
        comissao_dia = 0.0
        if data_norm in df_calculo.index:
            comissao_dia = df_calculo.at[data_norm, 'Comissao_Ind_Salao'] if dados_funcionario['setor'] == 'Salao' else \
                df_calculo.at[data_norm, 'Comissao_Ind_Cozinha']
            comissao_bruta_total += np.round(comissao_dia, 2)
            tabela += f"\n{data_norm.strftime('%d/%m/%Y'):<12} | {locale.currency(np.round(comissao_dia, 2), grouping=True, symbol='R$'):>18} | {locale.currency(comissao_bruta_total, grouping=True, symbol='R$'):>18}"
    footer = "\n" + "-" * 52 + f"\nTotal Bruto Calculado: {locale.currency(comissao_bruta_total, grouping=True, symbol='R$')}"
    return f"{header}{tabela}{footer}"


class AppGUI(tk.Tk):
    def __init__(self, diretorio_base):
        super().__init__()
        self.diretorio_base = diretorio_base
        self.title("Calculadora de Comissões")
        self.geometry("850x600")
        self.minsize(720, 550)
        self.dados_carregados = {}

        try:
            icon_path = os.path.join(self.diretorio_base, 'olv.ico')
            if os.path.exists(icon_path):
                self.iconbitmap(icon_path)
            else:
                png_icon_path = os.path.join(self.diretorio_base, 'olv.png')
                if os.path.exists(png_icon_path):
                    self.iconphoto(True, tk.PhotoImage(file=png_icon_path))
                else:
                    print("AVISO: Nenhum arquivo de ícone ('olv.ico' ou 'olv.png') encontrado.")
        except Exception as e:
            print(f"AVISO: Não foi possível carregar o ícone da janela: {e}")

        self.criar_widgets()

    def criar_widgets(self):
        self.configure(bg='black')
        style = ttk.Style(self)
        style.theme_use('vista')

        frame_controles = tk.Frame(self, bg="black");
        frame_controles.pack(side=tk.TOP, fill=tk.X, padx=10, pady=10)
        frame_acoes = tk.Frame(self, bg="black");
        frame_acoes.pack(side=tk.TOP, fill=tk.X, padx=10, pady=5)
        frame_saida = tk.Frame(self, bg="black");
        frame_saida.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(5, 10))

        tk.Label(frame_controles, text="Loja:", bg="black", fg="white", font=('Segoe UI', 10)).pack(side=tk.LEFT,
                                                                                                    padx=(0, 5))
        self.loja_var = tk.StringVar()
        ttk.Combobox(frame_controles, textvariable=self.loja_var,
                     values=['Cabo Frio', 'Itapeba', 'Niteroi', 'Sao Goncalo'],
                     state="readonly", width=20).pack(side=tk.LEFT, padx=5)

        tk.Label(frame_controles, text="Mês:", bg="black", fg="white", font=('Segoe UI', 10)).pack(side=tk.LEFT,
                                                                                                   padx=(15, 5))
        self.mes_var = tk.StringVar()
        ttk.Combobox(frame_controles, textvariable=self.mes_var, values=MESES_LIST, state="readonly", width=20).pack(
            side=tk.LEFT, padx=5)

        ttk.Button(frame_controles, text="Carregar Dados", command=self.carregar_dados).pack(side=tk.LEFT, padx=(20, 5))
        self.btn_relatorio = ttk.Button(frame_acoes, text="Calcular Comissões", command=self.rodar_relatorio_comissao,
                                        state="disabled")
        self.btn_relatorio.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=2)

        self.btn_faltas = ttk.Button(frame_acoes, text="Faltas e Presenças Individual",
                                     command=self.rodar_faltas_descontos, state="disabled")
        self.btn_faltas.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=2)

        self.btn_rastrear = ttk.Button(frame_acoes, text="Comissões Diarias Individual",
                                       command=self.rodar_rastrear_comissao, state="disabled")
        self.btn_rastrear.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=2)

        self.btn_exportar = ttk.Button(frame_controles, text="Exportar Excel", command=self.exportar_para_excel,
                                       state="disabled")
        self.btn_exportar.pack(side=tk.LEFT, padx=5)

        self.output_text = tk.Text(frame_saida, wrap=tk.NONE, font=("Courier New", 9), relief=tk.SUNKEN, borderwidth=1,
                                   bg="#1E1E1E", fg="#E0E0E0", insertbackground="white")
        v_scrollbar = ttk.Scrollbar(frame_saida, orient=tk.VERTICAL, command=self.output_text.yview)
        h_scrollbar = ttk.Scrollbar(frame_saida, orient=tk.HORIZONTAL, command=self.output_text.xview)
        self.output_text.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y);
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.output_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

    def set_output(self, texto):
        self.output_text.config(state=tk.NORMAL);
        self.output_text.delete('1.0', tk.END)
        self.output_text.insert(tk.END, texto);
        self.output_text.config(state=tk.DISABLED)

    def carregar_dados(self):
        self.set_output("")
        self.btn_exportar.config(state=tk.DISABLED)
        self.relatorio_final_df = None

        loja_str, mes_str = self.loja_var.get(), self.mes_var.get()
        if not loja_str or not mes_str: messagebox.showerror("Erro", "Selecione Loja e Mês."); return
        self.set_output(f"Carregando dados para {loja_str} - {mes_str}...");
        self.update_idletasks()
        ano_int = datetime.now().year;
        mes_num = MESES_MAP[mes_str.lower()]
        data_final = datetime(ano_int, mes_num, 17, 23, 59, 59)
        data_inicial = datetime((datetime(ano_int, mes_num, 1) - timedelta(days=1)).year,
                                (datetime(ano_int, mes_num, 1) - timedelta(days=1)).month, 18)

        caminho_loja = os.path.join(self.diretorio_base, loja_str)
        caminho_dados_mes_atual = os.path.join(caminho_loja, mes_str)

        # --- LÓGICA CORRIGIDA PARA BUSCAR DADOS DO MÊS ANTERIOR ---
        mes_anterior_num = data_inicial.month
        mes_anterior_str = MESES_LIST[mes_anterior_num - 1]
        caminho_dados_mes_anterior = os.path.join(caminho_loja, mes_anterior_str)

        caminho_folgas = os.path.join(caminho_loja, f'Folga {loja_str}.xlsx')

        # Passa uma lista com os dois caminhos para a função de vendas
        vendas_paths = [caminho_dados_mes_atual, caminho_dados_mes_anterior]
        vendas = calcular_vendas_diarias(vendas_paths, data_inicial, data_final)

        presencas = obter_presencas_por_funcionario(caminho_folgas, data_inicial, data_final)
        descontos = obter_descontos_detalhados(caminho_dados_mes_atual)

        if vendas is not None and presencas and descontos is not None:
            self.dados_carregados = {'vendas': vendas, 'presencas': presencas, 'descontos_df': descontos,
                                     'caminho_folgas': caminho_folgas, 'data_inicio': data_inicial,
                                     'data_final': data_final,
                                     'periodo_info': {'mes_str': mes_str, 'ano_int': ano_int, 'loja_str': loja_str}}
            self.set_output("Dados carregados com sucesso! Selecione uma opção de análise.")
            self.btn_relatorio.config(state=tk.NORMAL);
            self.btn_rastrear.config(state=tk.NORMAL);
            self.btn_faltas.config(state=tk.NORMAL)
        else:
            self.set_output("ERRO: Falha ao carregar dados essenciais.");
            self.dados_carregados = {}
            self.btn_relatorio.config(state=tk.DISABLED);
            self.btn_faltas.config(state=tk.DISABLED)

    def rodar_relatorio_comissao(self):
        if not self.dados_carregados: messagebox.showerror("Erro", "Carregue os dados."); return
        self.set_output("Calculando relatório de comissão...");
        self.update_idletasks()

        self.relatorio_final_df = gerar_relatorio_comissao_dataframe(self.dados_carregados['presencas'],
                                                                     self.dados_carregados['vendas'],
                                                                     self.dados_carregados['descontos_df'])

        if self.relatorio_final_df is None:
            self.set_output("Nenhum funcionário ativo foi encontrado ou teve comissão no período.")
            self.btn_exportar.config(state=tk.DISABLED)
            return

        header = "=" * 100 + f"\nRELATÓRIO DE COMISSÃO - {self.dados_carregados['periodo_info']['mes_str']}/{self.dados_carregados['periodo_info']['ano_int']} ({self.dados_carregados['periodo_info']['loja_str']})\n" + "=" * 100
        relatorio_formatado_df = self.relatorio_final_df.copy()
        for col in relatorio_formatado_df.columns:
            relatorio_formatado_df[col] = relatorio_formatado_df[col].apply(
                lambda x: locale.currency(x, grouping=True, symbol='R$'))
        formatters = {col: lambda x: f"{x: >18}" for col in relatorio_formatado_df.columns}
        tabela_formatada = relatorio_formatado_df.to_string(formatters=formatters)

        self.set_output(f"{header}\n\n{tabela_formatada}")
        self.btn_exportar.config(state=tk.NORMAL)

    def rodar_faltas_descontos(self):
        if not self.dados_carregados: messagebox.showerror("Erro", "Carregue os dados."); return
        nome_func = simpledialog.askstring("Analisar Funcionário", "Digite o nome completo do funcionário:")
        if nome_func:
            self.set_output(f"Gerando relatório de ocorrências para {nome_func}...");
            self.update_idletasks()

            soma_descontos = self.dados_carregados['descontos_df'].sum(axis=1)
            soma_descontos.index = soma_descontos.index.map(lambda x: normalizar_nome(str(x)))
            descontos_dict = soma_descontos.to_dict()

            resultado_texto = gerar_relatorio_faltas_texto(self.dados_carregados['caminho_folgas'], descontos_dict,
                                                           self.dados_carregados['data_inicio'],
                                                           self.dados_carregados['data_final'], nome_func)
            self.set_output(resultado_texto)

    def rodar_rastrear_comissao(self):
        if not self.dados_carregados: messagebox.showerror("Erro", "Carregue os dados."); return
        nome_func = simpledialog.askstring("Rastrear Comissão", "Digite o nome completo do funcionário:")
        if nome_func:
            self.set_output(f"Gerando rastreio de comissão para {nome_func}...");
            self.update_idletasks()
            resultado_texto = gerar_relatorio_rastreio_texto(nome_func, self.dados_carregados['presencas'],
                                                             self.dados_carregados['vendas'])
            self.set_output(resultado_texto)

    def exportar_para_excel(self):
        if self.relatorio_final_df is None or self.relatorio_final_df.empty:
            messagebox.showerror("Erro", "Nenhum relatório para exportar. Calcule a comissão primeiro.")
            return
        try:
            info = self.dados_carregados['periodo_info']
            loja, mes, ano = info['loja_str'], info['mes_str'], info['ano_int']
            caminho_destino = os.path.join(self.diretorio_base, loja, mes)
            os.makedirs(caminho_destino, exist_ok=True)
            nome_arquivo_saida = f"Comissoes {loja} {mes} {ano}.xlsx"
            caminho_saida = os.path.join(caminho_destino, nome_arquivo_saida)

            presencas = self.dados_carregados['presencas']
            setor_map = {func: dados['setor'] for func, dados in presencas.items()}

            df_completo = self.relatorio_final_df.copy()
            df_completo['Setor'] = df_completo.index.map(setor_map)

            df_salao = df_completo[df_completo['Setor'] == 'Salao'].drop(columns=['Setor'])
            df_cozinha = df_completo[df_completo['Setor'] == 'Cozinha'].drop(columns=['Setor'])

            with pd.ExcelWriter(caminho_saida, engine='openpyxl') as writer:
                if not df_salao.empty:
                    df_salao.to_excel(writer, sheet_name='Salao', index=True, float_format="%.2f")
                if not df_cozinha.empty:
                    df_cozinha.to_excel(writer, sheet_name='Cozinha', index=True, float_format="%.2f")

            messagebox.showinfo("Sucesso", f"Relatório salvo com sucesso em:\n{caminho_saida}")
        except Exception as e:
            messagebox.showerror("Erro ao Salvar", f"Não foi possível salvar o arquivo Excel:\n{e}")


if __name__ == "__main__":
    try:
        locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8')
    except:
        pass

    if getattr(sys, 'frozen', False):
        diretorio_base_app = os.path.dirname(sys.executable)
    else:
        diretorio_base_app = os.path.dirname(os.path.abspath(__file__))

    app = AppGUI(diretorio_base_app)
    app.mainloop()