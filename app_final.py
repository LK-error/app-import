# ======================================================================================
# 1. IMPORTAÇÕES NECESSÁRIAS
# ======================================================================================
import customtkinter as ctk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os
import re
from datetime import datetime
import threading
import json
import subprocess
import sys
import webbrowser
from dateutil.relativedelta import relativedelta
from calendar import monthrange
import requests

# ======================================================================================
# CLASSE TOOLTIP PERSONALIZADA
# ======================================================================================
class ToolTip:
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tip_window = None
        self.widget.bind("<Enter>", self.show_tip)
        self.widget.bind("<Leave>", self.hide_tip)
    def show_tip(self, event=None):
        if self.tip_window or not self.text: return
        x, y, _, _ = self.widget.bbox("insert")
        x = x + self.widget.winfo_rootx() + 25
        y = y + self.widget.winfo_rooty() + 20
        self.tip_window = ctk.CTkToplevel(self.widget)
        self.tip_window.wm_overrideredirect(True)
        self.tip_window.wm_geometry(f"+{x}+{y}")
        label = ctk.CTkLabel(self.tip_window, text=self.text, justify='left',
                             fg_color=("#FFFFE0", "#1E1E1E"), text_color=("#000000", "#FFFFFF"),
                             corner_radius=6, padx=8, pady=4)
        label.pack(ipadx=1)
    def hide_tip(self, event=None):
        if self.tip_window: self.tip_window.destroy()
        self.tip_window = None

# ======================================================================================
# 2. LÓGICA DE PROCESSAMENTO (VERSÃO FINALÍSSIMA)
# ======================================================================================

def buscar_serie_historica_ipca_e(data_inicio, data_fim):
    try:
        print(f"INFO: Buscando série histórica do IPCA-E de {data_inicio.strftime('%d/%m/%Y')} até {data_fim.strftime('%d/%m/%Y')}")
        url = f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.4447/dados?formato=json&dataInicial={data_inicio.strftime('%d/%m/%Y')}&dataFinal={data_fim.strftime('%d/%m/%Y')}"
        response = requests.get(url, timeout=10)
        response.raise_for_status()
        data = response.json()
        if not data: return pd.DataFrame()
        df_ipca = pd.DataFrame(data)
        df_ipca['data'] = pd.to_datetime(df_ipca['data'], dayfirst=True)
        df_ipca['valor'] = pd.to_numeric(df_ipca['valor']) / 100.0
        df_ipca = df_ipca.set_index('data')
        print("INFO: Série histórica do IPCA-E carregada com sucesso.")
        return df_ipca
    except requests.exceptions.RequestException as e:
        messagebox.showerror("Erro de Conexão", f"Não foi possível buscar os dados históricos. Verifique sua conexão.\nErro: {e}")
        return None

def processar_padrao_geral(caminho_arquivo, adicionar_30_percent):
    print("Iniciando 'processar_padrao_geral' com lógica unificada...")
    colunas_finais = ["CODIGO", "DEVEDOR", "CPF/ CNPJ", "RG", "CONJUGE", "CONJUGE CPF", "CONJUGE RG", "ESTADO", "CIDADE", "LOGRADOURO DEVEDOR", "NUMERO ENDEREÇO DEVEDOR", "BAIRRO DEVEDOR", "CEP DEVEDOR", "COMPLEMENTO DEVEDOR", "AVALISTA", "CPF", "RG", "CIDADE", "LOGRADOURO", "ANO DO DEBITO", "VALOR ATUALIZADO", "OBSERVAÇÃO", "TELEFONE", "CELULAR"]
    
    df = pd.read_excel(caminho_arquivo, dtype=str)
    df.columns = df.columns.str.strip()

    hoje = datetime.today()
    def get_data_base(row):
        # A única fonte de data é a coluna 'ANO DO DEBITO'
        date_or_year_str = row.get("ANO DO DEBITO")
        
        if pd.isna(date_or_year_str) or str(date_or_year_str).strip() in ['', 'nan']:
            return pd.NaT

        date_or_year_str = str(date_or_year_str).strip()

        # Tenta ler como data completa primeiro (ex: "01/06/2018")
        dt = pd.to_datetime(date_or_year_str, errors='coerce', dayfirst=True)
        if pd.notna(dt):
            return dt

        # Se falhar, tenta ler como apenas um ano (ex: "2018" ou "2018.0")
        try:
            ano_int = int(float(date_or_year_str))
            ano_atual = hoje.year
            if ano_int == ano_atual: return pd.to_datetime(f"{ano_int}-01-01")
            elif ano_int < ano_atual: return pd.to_datetime(f"{ano_int}-06-01")
            else: return pd.NaT # Ano futuro
        except (ValueError, TypeError):
            return pd.NaT

    df['DATA_BASE_CALCULO'] = df.apply(get_data_base, axis=1)
    df = df.rename(columns={'VALOR ATUALIZADO': 'SALDO'})
    
    datas_validas = df['DATA_BASE_CALCULO'].dropna()
    if datas_validas.empty:
        messagebox.showwarning("Aviso", "Nenhuma data ou ano válido pôde ser processado.")
        df_final = df.drop(columns=['DATA_BASE_CALCULO'], errors='ignore')
        for col in colunas_finais:
            if col not in df_final.columns: df_final[col] = ""
        return df_final

    ipca_historico = buscar_serie_historica_ipca_e(datas_validas.min(), hoje)
    if ipca_historico is None: return None

    if 'SALDO' in df.columns:
        df['VALOR ORIGINAL NUM'] = pd.to_numeric(df['SALDO'], errors='coerce')
        obs_original = df.get('OBSERVAÇÃO', pd.Series(dtype=str)).fillna('').astype(str)
        df['OBSERVAÇÃO'] = "Valor original: R$ " + df['SALDO'].fillna('0') + ". " + obs_original
    else:
        df['VALOR ORIGINAL NUM'] = 0
        messagebox.showwarning("Aviso", "Coluna de valor ('VALOR ATUALIZADO') não encontrada.")

    def calcular_valor_abacus_completo(row):
        saldo_inicial = row.get("VALOR ORIGINAL NUM")
        data_base = row.get("DATA_BASE_CALCULO")
        
        if pd.isna(saldo_inicial) or saldo_inicial == 0 or pd.isna(data_base):
            return row.get('SALDO')

        valor_corrigido = saldo_inicial
        periodo_correcao = pd.date_range(start=data_base, end=hoje, freq='MS')
        
        for mes in periodo_correcao:
            indices_aplicaveis = ipca_historico[ipca_historico.index <= mes].tail(1)
            ipca_do_mes = indices_aplicaveis['valor'].iloc[0] if not indices_aplicaveis.empty else 0.0
            valor_corrigido *= (1 + ipca_do_mes)

        diff = relativedelta(hoje, data_base)
        meses_cheios = diff.years * 12 + diff.months
        dias_no_ultimo_mes = monthrange(hoje.year, hoje.month)[1]
        fracao_mes = diff.days / dias_no_ultimo_mes if dias_no_ultimo_mes > 0 else 0
        total_meses_prorata = meses_cheios + fracao_mes
        
        taxa_juros_total = total_meses_prorata * 0.01
        valor_juros = valor_corrigido * taxa_juros_total
        
        return valor_corrigido + valor_juros

    df["VALOR ATUALIZADO"] = df.apply(calcular_valor_abacus_completo, axis=1)

    if adicionar_30_percent:
        df["VALOR ATUALIZADO"] = pd.to_numeric(df["VALOR ATUALIZADO"], errors='coerce') * 1.30
        df['OBSERVAÇÃO'] += " | Acréscimo de 30% aplicado."

    df["VALOR ATUALIZADO"] = pd.to_numeric(df["VALOR ATUALIZADO"], errors='coerce').round(2)
    
    df['ANO DO DEBITO'] = df['DATA_BASE_CALCULO'].dt.year.astype('Int64').astype(str).replace('<NA>', '')
    
    df = df.drop(columns=['VALOR ORIGINAL NUM', 'DATA_BASE_CALCULO'], errors='ignore')
    for col in colunas_finais:
        if col not in df.columns: df[col] = ""
            
    return df[colunas_finais]

## SUAS OUTRAS 3 FUNÇÕES DE PROCESSAMENTO CONTINUAM AQUI ##
def processar_padrao_a(caminho_arquivo): pass
def processar_padrao_a_ajustado(caminho_arquivo): pass
def processar_padrao_b(caminho_arquivo): pass

# ======================================================================================
# 3. INTERFACE GRÁFICA (GUI)
# ======================================================================================
ARQUIVO_HISTORICO = 'historico.json'
class AppModerno(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Automatizador de Planilhas v11 (Final)")
        self.geometry("800x750")
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")
        self.caminho_arquivo = ""
        self.caminho_historico_selecionado = ""
        self.historico_arquivos = self.carregar_historico()
        top_frame = ctk.CTkFrame(self)
        top_frame.pack(padx=20, pady=(20, 10), fill="x")
        label_titulo = ctk.CTkLabel(top_frame, text="Tratamento de Planilhas", font=ctk.CTkFont(size=20, weight="bold"))
        label_titulo.pack(pady=(10, 20))
        self.padrao_selecionado = ctk.StringVar(value="Padrão Geral")
        self.combo_padrao = ctk.CTkComboBox(top_frame, variable=self.padrao_selecionado, values=["Padrão Geral", "Padrão A - Innovar", "Padrão A - Innovar (Ajustado)", "Padrão B - Innovar"], state="readonly", command=self.toggle_opcoes_geral)
        self.combo_padrao.pack(pady=10)
        self.frame_geral_opts = ctk.CTkFrame(top_frame, fg_color="transparent")
        self.add_30_percent_var = ctk.BooleanVar()
        self.check_add_30 = ctk.CTkCheckBox(self.frame_geral_opts, text="Adicionar 30% ao valor atualizado", variable=self.add_30_percent_var)
        self.check_add_30.pack(pady=5)
        ToolTip(self.check_add_30, text="Se marcado, aplica um acréscimo de 30%\nsobre o valor final calculado.")
        file_frame = ctk.CTkFrame(top_frame, fg_color="transparent")
        file_frame.pack(pady=10)
        self.btn_selecionar = ctk.CTkButton(file_frame, text="Selecionar Arquivo", command=self.selecionar_arquivo)
        self.btn_selecionar.pack(side="left", padx=5)
        self.combo_historico = ctk.CTkOptionMenu(file_frame, values=["Histórico Vazio"], command=self.carregar_do_historico)
        self.combo_historico.pack(side="left", padx=5)
        self.btn_abrir_excel = ctk.CTkButton(file_frame, text="Abrir no Excel", command=self.abrir_arquivo_no_excel, state="disabled")
        self.btn_abrir_excel.pack(side="left", padx=5)
        self.atualizar_combo_historico()
        self.label_arquivo_selecionado = ctk.CTkLabel(top_frame, text="Nenhum arquivo selecionado", text_color="gray", wraplength=700)
        self.label_arquivo_selecionado.pack(pady=5)
        preview_frame = ctk.CTkFrame(self)
        preview_frame.pack(padx=20, pady=10, fill="both", expand=True)
        label_preview = ctk.CTkLabel(preview_frame, text="Preview do Arquivo (5 primeiras linhas)")
        label_preview.pack(pady=5)
        self.tree = ttk.Treeview(preview_frame, show="headings")
        self.tree.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        scrollbar = ttk.Scrollbar(preview_frame, orient="vertical", command=self.tree.yview)
        scrollbar.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=scrollbar.set)
        bottom_frame = ctk.CTkFrame(self)
        bottom_frame.pack(padx=20, pady=(10, 20), fill="x")
        self.btn_processar = ctk.CTkButton(bottom_frame, text="Processar Planilha", height=40, state="disabled", command=self.iniciar_processamento)
        self.btn_processar.pack(pady=10)
        self.barra_progresso = ctk.CTkProgressBar(bottom_frame, mode="indeterminate")
        self.theme_switch = ctk.CTkSwitch(self, text="Dark Mode", command=self.mudar_tema)
        self.theme_switch.place(relx=0.98, rely=0.02, anchor="ne")
        if ctk.get_appearance_mode().lower() == "dark":
            self.theme_switch.select()
        self.btn_updates = ctk.CTkButton(self, text="Verificar Atualizações", command=self.verificar_updates)
        self.btn_updates.place(relx=0.02, rely=0.98, anchor="sw")
        self.toggle_opcoes_geral()

    def abrir_arquivo_no_excel(self):
        if self.caminho_historico_selecionado and os.path.exists(self.caminho_historico_selecionado):
            try:
                if sys.platform == "win32": os.startfile(self.caminho_historico_selecionado)
                elif sys.platform == "darwin": subprocess.run(["open", self.caminho_historico_selecionado])
                else: subprocess.run(["xdg-open", self.caminho_historico_selecionado])
            except Exception as e: messagebox.showerror("Erro", f"Não foi possível abrir o arquivo:\n{e}")
        else: messagebox.showwarning("Aviso", "Nenhum arquivo válido selecionado no histórico.")
    
    def verificar_updates(self):
        url = "https://floresadvog.sharepoint.com/sites/FloresAdvogados-RecAtivos/Documentos%20Compartilhados/Forms/AllItems.aspx?FolderCTID=0x0120008133FB38D05A2A4A88888BBF019341F3&id=%2Fsites%2FFloresAdvogados%2DRecAtivos%2FDocumentos%20Compartilhados%2FRec%20Ativos%2F002ucas%2E%20B%2FApp%20importa%C3%A7%C3%B5es"
        messagebox.showinfo("Verificar Atualizações", "Você será redirecionado para a pasta de download para baixar a versão mais recente.")
        webbrowser.open(url)

    def mudar_tema(self):
        mode = "Dark" if self.theme_switch.get() else "Light"
        ctk.set_appearance_mode(mode)
        
    def carregar_historico(self):
        try:
            with open(ARQUIVO_HISTORICO, 'r') as f: return json.load(f)
        except (FileNotFoundError, json.JSONDecodeError): return []
        
    def salvar_no_historico(self, caminho):
        if caminho in self.historico_arquivos: self.historico_arquivos.remove(caminho)
        self.historico_arquivos.insert(0, caminho)
        self.historico_arquivos = self.historico_arquivos[:5]
        with open(ARQUIVO_HISTORICO, 'w') as f: json.dump(self.historico_arquivos, f)
        self.atualizar_combo_historico()
        
    def atualizar_combo_historico(self):
        if not self.historico_arquivos:
            self.combo_historico.configure(values=["Histórico Vazio"], state="disabled")
            self.combo_historico.set("Histórico Vazio")
        else:
            self.combo_historico.configure(values=["Selecione do Histórico"] + self.historico_arquivos, state="normal")
            self.combo_historico.set("Selecione do Histórico")
            
    def carregar_do_historico(self, escolha: str):
        if escolha != "Selecione do Histórico" and os.path.exists(escolha):
            self.caminho_arquivo = escolha
            self.caminho_historico_selecionado = escolha
            self.finalizar_selecao_arquivo()
            self.btn_abrir_excel.configure(state="normal")
        else:
            self.caminho_historico_selecionado = ""
            self.btn_abrir_excel.configure(state="disabled")
            if escolha != "Selecione do Histórico": messagebox.showwarning("Aviso", "Arquivo não encontrado no caminho original.")
    
    def mostrar_preview(self):
        for i in self.tree.get_children(): self.tree.delete(i)
        self.tree["columns"] = []
        try:
            df_preview = pd.read_excel(self.caminho_arquivo, nrows=5)
            self.tree["columns"] = list(df_preview.columns)
            for col in df_preview.columns:
                self.tree.heading(col, text=col)
                self.tree.column(col, width=120, anchor="w")
            for _, row in df_preview.iterrows(): self.tree.insert("", "end", values=list(row))
        except Exception as e:
            self.label_arquivo_selecionado.configure(text=f"Erro ao ler preview: {e}", text_color="red")
            self.btn_processar.configure(state="disabled")
            
    def selecionar_arquivo(self):
        caminho = filedialog.askopenfilename(title="Selecione uma planilha Excel", filetypes=(("Arquivos Excel", "*.xlsx;*.xls"), ("Todos os arquivos", "*.*")))
        if caminho:
            self.caminho_arquivo = caminho
            self.finalizar_selecao_arquivo()
            
    def finalizar_selecao_arquivo(self):
        nome_arquivo = os.path.basename(self.caminho_arquivo)
        self.label_arquivo_selecionado.configure(text=nome_arquivo, text_color="green")
        self.btn_processar.configure(state="normal")
        self.mostrar_preview()
        self.combo_historico.set("Selecione do Histórico")
        self.btn_abrir_excel.configure(state="disabled")
        
    def salvar_arquivo(self, df):
        nome_original = os.path.basename(self.caminho_arquivo)
        nome_sugerido = f"TRATADA_{nome_original}"
        caminho_salvar = filedialog.asksaveasfilename(title="Salvar planilha tratada", initialfile=nome_sugerido, defaultextension=".xlsx", filetypes=(("Arquivos Excel", "*.xlsx"),))
        if caminho_salvar:
            df.to_excel(caminho_salvar, index=False)
            messagebox.showinfo("Sucesso", f"Planilha salva em:\n{caminho_salvar}")
            self.salvar_no_historico(self.caminho_arquivo)
            
    def toggle_opcoes_geral(self, event=None):
        if self.padrao_selecionado.get() == "Padrão Geral": self.frame_geral_opts.pack(pady=5)
        else: self.frame_geral_opts.pack_forget()
        
    def iniciar_processamento(self):
        if not self.caminho_arquivo: messagebox.showerror("Erro", "Nenhum arquivo selecionado."); return
        self.btn_processar.configure(state="disabled", text="Processando...")
        self.btn_selecionar.configure(state="disabled")
        self.combo_padrao.configure(state="disabled")
        self.combo_historico.configure(state="disabled")
        self.btn_abrir_excel.configure(state="disabled")
        self.barra_progresso.pack(pady=(5, 10), fill="x", padx=20)
        self.barra_progresso.start()
        thread = threading.Thread(target=self.processar_em_background)
        thread.start()
        
    def processar_em_background(self):
        padrao = self.padrao_selecionado.get()
        df_final = None
        try:
            print(f"--- Iniciando processamento com o padrão: '{padrao}' ---")
            if padrao == "Padrão Geral": df_final = processar_padrao_geral(self.caminho_arquivo, adicionar_30_percent=self.add_30_percent_var.get())
            elif padrao == "Padrão A - Innovar": df_final = processar_padrao_a(self.caminho_arquivo)
            elif padrao == "Padrão A - Innovar (Ajustado)": df_final = processar_padrao_a_ajustado(self.caminho_arquivo)
            elif padrao == "Padrão B - Innovar": df_final = processar_padrao_b(self.caminho_arquivo)
            if df_final is not None:
                print(f"--- Processamento para o padrão '{padrao}' concluído. DataFrame final tem {len(df_final)} linhas. ---")
                self.salvar_arquivo(df_final)
            else:
                print(f"--- Processamento para o padrão '{padrao}' falhou e retornou None. ---")
        except Exception as e:
            print(f"!!! OCORREU UM ERRO DURANTE O PROCESSAMENTO: {e} !!!")
            messagebox.showerror("Erro no Processamento", f"Ocorreu um erro inesperado:\n{e}")
        finally:
            self.after(0, self.finalizar_processamento)
            
    def finalizar_processamento(self):
        self.barra_progresso.stop()
        self.barra_progresso.pack_forget()
        self.btn_processar.configure(state="normal", text="Processar Planilha")
        self.btn_selecionar.configure(state="normal")
        self.combo_padrao.configure(state="readonly")
        self.atualizar_combo_historico()

# ======================================================================================
# 4. INICIALIZAÇÃO DO APLICATIVO
# ======================================================================================
if __name__ == "__main__":
    app = AppModerno()
    app.mainloop()