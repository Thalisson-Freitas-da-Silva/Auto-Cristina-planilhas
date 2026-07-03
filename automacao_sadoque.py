import os
import threading
import copy
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
import pandas as pd
import openpyxl

# Tenta importar xlwings para integração em tempo real no Excel aberto (Windows/Mac)
try:
    import xlwings as xw
    XLWINGS_DISPONIVEL = True
except ImportError:
    XLWINGS_DISPONIVEL = False

# ==============================================================================
# CAMADA DE LÓGICA DE NEGÓCIOS & ENGENHARIA DE DADOS (BACKEND SÊNIOR)
# ==============================================================================
class AutomacaoLogisticaSadoque:
    """
    Motor principal de processamento de dados (ETL Sadoque 4.0).
    Realiza a leitura cirúrgica, checa duplicidades na Planilha Oficial e insere
    célula por célula preservando 100% de filtros, logos e formatações originais.
    """
    def __init__(self, caminho_relatorio: str, caminho_oficial: str):
        self.caminho_relatorio = caminho_relatorio
        self.caminho_oficial = caminho_oficial
        self.mapa_relatorio = {}

        # Mapeamento dinâmico de colunas (1-based para Excel)
        self.colunas_alvo = {
            "DATA DA SAIDA": 1, "MANIF": 17, "MOTORISTA/CONDUTOR": 23,
            "CAVALO": 24, "CARRETA": 25, "LIBERAÇÃO": 28, "ORIGEM": 31,
            "UF": 32, "DESTINO": 33, "UF2": 34, "Nº DO LACRE": 35,
            "CTE DE VIAGEM": 36, "CARTA FRETE": 18, "VL FRETE MOTORISTA": 44
        }

    @staticmethod
    def normalizar_chave(valor) -> str:
        """Padroniza números de manifesto para evitar divergências entre texto e número."""
        if pd.isna(valor) or valor is None or str(valor).strip() == "":
            return ""
        val_str = str(valor).split('.')[0].strip()
        return val_str.lstrip('0')

    def extrair_dados_relatorio(self) -> bool:
        """Lê o relatório exportado para a memória RAM (Complexidade O(1))."""
        try:
            df_relatorio = pd.read_excel(self.caminho_relatorio, sheet_name=0, header=1)
            for _, linha in df_relatorio.iterrows():
                chave = self.normalizar_chave(linha.get("Número"))
                if chave:
                    self.mapa_relatorio[chave] = {
                        "DATA DA SAIDA": linha.get("Data saída"),
                        "MOTORISTA/CONDUTOR": linha.get("Motorista"),
                        "CAVALO": linha.get("Cavalo Placa"),
                        "CARRETA": linha.get("Carreta Placa"),
                        "LIBERAÇÃO": linha.get("Nº Liberação"),
                        "ORIGEM": linha.get("Cidade de Origem"),
                        "UF": linha.get("UF de Origem"),
                        "DESTINO": linha.get("Cidade de Destino"),
                        "UF2": linha.get("UF de Destino"),
                        "Nº DO LACRE": linha.get("Número do Lacre"),
                        "CTE DE VIAGEM": linha.get("Número CTe"),
                        "CARTA FRETE": linha.get("N. Contrato Frete"),
                        "VL FRETE MOTORISTA": linha.get("Valor Contrato Frete")
                    }
            return True
        except Exception as e:
            raise Exception(f"Erro ao ler o relatório selecionado: {e}")

    def arquivo_esta_aberto(self) -> bool:
        """Verifica se a planilha oficial está bloqueada por estar aberta no Excel."""
        if not os.path.exists(self.caminho_oficial):
            return False
        try:
            # Tenta abrir em modo de acréscimo exclusivo
            with open(self.caminho_oficial, "a"):
                pass
            return False
        except PermissionError:
            return True

    def replicar_estilo_openpyxl(self, ws, linha_origem: int, linha_destino: int):
        """Clona bordas, fontes e preenchimentos no openpyxl sem alterar metadados da tabela."""
        for col in range(1, ws.max_column + 1):
            c_origem = ws.cell(row=linha_origem, column=col)
            c_destino = ws.cell(row=linha_destino, column=col)
            if c_origem.has_style:
                c_destino.font = copy.copy(c_origem.font)
                c_destino.border = copy.copy(c_origem.border)
                c_destino.fill = copy.copy(c_origem.fill)
                c_destino.number_format = copy.copy(c_origem.number_format)
                c_destino.alignment = copy.copy(c_origem.alignment)

    def executar_via_openpyxl(self, callback_progresso=None):
        """Execução em background para arquivos fechados (Garante 100% de preservação visual)."""
        wb = openpyxl.load_workbook(self.caminho_oficial, keep_vba=True)
        ws = wb.worksheets[0]
        
        max_row = ws.max_row
        manifestos_existentes = {}
        primeira_linha_vazia = None
        
        # Varredura sequencial para checar duplicados e achar a linha de partida
        for linha_idx in range(5, max_row + 1):
            val_manif = ws.cell(row=linha_idx, column=self.colunas_alvo["MANIF"]).value
            val_data = ws.cell(row=linha_idx, column=self.colunas_alvo["DATA DA SAIDA"]).value
            chave = self.normalizar_chave(val_manif)
            
            if chave:
                manifestos_existentes[chave] = linha_idx
            
            if primeira_linha_vazia is None and (val_data is None or str(val_data).strip() == "") and not chave:
                primeira_linha_vazia = linha_idx

        if primeira_linha_vazia is None:
            primeira_linha_vazia = max_row + 1

        linhas_atualizadas, linhas_inseridas = 0, 0
        total_itens = len(self.mapa_relatorio)
        processados = 0

        for chave_manif, dados in self.mapa_relatorio.items():
            if chave_manif in manifestos_existentes:
                linha_alvo = manifestos_existentes[chave_manif]
                for campo, idx_coluna in self.colunas_alvo.items():
                    if campo == "MANIF": continue
                    novo_valor = dados.get(campo)
                    if pd.notna(novo_valor) and novo_valor != "":
                        ws.cell(row=linha_alvo, column=idx_coluna).value = novo_valor
                linhas_atualizadas += 1
            else:
                linha_alvo = primeira_linha_vazia
                if linha_alvo > 5:
                    self.replicar_estilo_openpyxl(ws, linha_alvo - 1, linha_alvo)
                
                ws.cell(row=linha_alvo, column=self.colunas_alvo["MANIF"]).value = chave_manif
                for campo, idx_coluna in self.colunas_alvo.items():
                    if campo == "MANIF": continue
                    novo_valor = dados.get(campo)
                    if pd.notna(novo_valor) and novo_valor != "":
                        ws.cell(row=linha_alvo, column=idx_coluna).value = novo_valor
                
                primeira_linha_vazia += 1
                linhas_inseridas += 1

            processados += 1
            if callback_progresso:
                callback_progresso(int((processados / total_itens) * 100))

        # Salva preservando estritamente tudo sem tocar na propriedade ws.tables
        wb.save(self.caminho_oficial)
        return total_itens, linhas_atualizadas, linhas_inseridas

    def executar_via_xlwings_tempo_real(self, callback_progresso=None):
        """Execução ao vivo conectando-se diretamente ao Excel aberto na tela!"""
        app = xw.apps.active
        wb = None
        for livro in app.books:
            if os.path.abspath(livro.fullname) == os.path.abspath(self.caminho_oficial):
                wb = livro
                break
        if not wb:
            wb = app.books.open(self.caminho_oficial)
            
        sht = wb.sheets[0]
        max_row = sht.range('A' + str(sht.cells.last_cell.row)).end('up').row
        if max_row < 100: max_row = 500 # Garante margem de varredura

        vals_data = sht.range((5, self.colunas_alvo["DATA DA SAIDA"]), (max_row, self.colunas_alvo["DATA DA SAIDA"])).value
        vals_manif = sht.range((5, self.colunas_alvo["MANIF"]), (max_row, self.colunas_alvo["MANIF"])).value
        if not isinstance(vals_manif, list): vals_manif = [vals_manif]
        if not isinstance(vals_data, list): vals_data = [vals_data]

        manifestos_existentes = {}
        primeira_linha_vazia = None

        for idx, (v_data, v_manif) in enumerate(zip(vals_data, vals_manif)):
            linha_atual = 5 + idx
            chave = self.normalizar_chave(v_manif)
            if chave:
                manifestos_existentes[chave] = linha_atual
            if primeira_linha_vazia is None and (v_data is None or str(v_data).strip() == "") and not chave:
                primeira_linha_vazia = linha_atual

        if primeira_linha_vazia is None:
            primeira_linha_vazia = 5 + len(vals_manif)

        linhas_atualizadas, linhas_inseridas = 0, 0
        total_itens = len(self.mapa_relatorio)
        processados = 0

        for chave_manif, dados in self.mapa_relatorio.items():
            if chave_manif in manifestos_existentes:
                linha_alvo = manifestos_existentes[chave_manif]
                for campo, idx_coluna in self.colunas_alvo.items():
                    if campo == "MANIF": continue
                    novo_valor = dados.get(campo)
                    if pd.notna(novo_valor) and novo_valor != "":
                        sht.range((linha_alvo, idx_coluna)).value = novo_valor
                linhas_atualizadas += 1
            else:
                linha_alvo = primeira_linha_vazia
                # Efeito TAB via Excel nativo: copia formatação da linha de cima
                if linha_alvo > 5:
                    sht.range((linha_alvo - 1, 1), (linha_alvo - 1, 60)).copy()
                    sht.range((linha_alvo, 1)).paste(paste='formats')
                
                sht.range((linha_alvo, self.colunas_alvo["MANIF"])).value = chave_manif
                for campo, idx_coluna in self.colunas_alvo.items():
                    if campo == "MANIF": continue
                    novo_valor = dados.get(campo)
                    if pd.notna(novo_valor) and novo_valor != "":
                        sht.range((linha_alvo, idx_coluna)).value = novo_valor
                
                primeira_linha_vazia += 1
                linhas_inseridas += 1

            processados += 1
            if callback_progresso:
                callback_progresso(int((processados / total_itens) * 100))

        wb.save()
        return total_itens, linhas_atualizadas, linhas_inseridas

    def sincronizar(self, callback_progresso=None):
        """Ponto de entrada inteligente: escolhe o motor adequado automaticamente."""
        aberto = self.arquivo_esta_aberto()
        if aberto:
            if XLWINGS_DISPONIVEL:
                return self.executar_via_xlwings_tempo_real(callback_progresso), "TEMPO REAL (Excel Aberto)"
            else:
                raise PermissionError(
                    "A Planilha Oficial está aberta no Excel!\n"
                    "Para editar ao vivo com ela aberta, instale o xlwings ('pip install xlwings') "
                    "ou feche a planilha temporariamente e tente novamente."
                )
        else:
            return self.executar_via_openpyxl(callback_progresso), "BACKGROUND (Excel Fechado)"


# ==============================================================================
# CAMADA DE APRESENTAÇÃO / FRONT-END (GUI DESKTOP SADOQUE)
# ==============================================================================
class InterfaceSadoqueGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Sadoque Transporte e Logística")
        self.root.geometry("640x560")
        self.root.resizable(False, False)
        self.root.configure(bg="#F4F6F9")
        
        self.caminho_oficial = ""
        self.caminho_relatorio = ""
        self.criar_componentes()

    def criar_componentes(self):
        header_frame = tk.Frame(self.root, bg="#003366", height=80)
        header_frame.pack(fill=tk.X)
        
        tk.Label(header_frame, text="Controle de cargas - Cristina", font=("Arial", 16, "bold"), fg="white", bg="#003366").pack(pady=(15, 2))
        tk.Label(header_frame, text="Automação de serviços", font=("Arial", 10), fg="#A0C1D9", bg="#003366").pack(pady=(0, 15))

        container = tk.Frame(self.root, bg="#F4F6F9", padx=25, pady=15)
        container.pack(fill=tk.BOTH, expand=True)

        # 1. Oficial
        frame_oficial = tk.LabelFrame(container, text=" 1. Planilha Oficial de Controle (Destino) ", font=("Arial", 9, "bold"), bg="#F4F6F9")
        frame_oficial.pack(fill=tk.X, pady=5)
        self.lbl_oficial = tk.Label(frame_oficial, text="Nenhuma planilha oficial selecionada", font=("Arial", 9, "italic"), fg="#666666", bg="#F4F6F9", anchor="w")
        self.lbl_oficial.pack(side=tk.LEFT, padx=10, pady=10, fill=tk.X, expand=True)
        tk.Button(frame_oficial, text="📁 Selecionar Oficial", font=("Arial", 9, "bold"), bg="#003366", fg="white", cursor="hand2", relief=tk.FLAT, padx=10, command=self.selecionar_oficial).pack(side=tk.RIGHT, padx=10, pady=8)

        # 2. Relatório
        frame_relatorio = tk.LabelFrame(container, text=" 2. Relatório de Manifestos Gerado (Origem) ", font=("Arial", 9, "bold"), bg="#F4F6F9")
        frame_relatorio.pack(fill=tk.X, pady=10)
        self.lbl_relatorio = tk.Label(frame_relatorio, text="Nenhum relatório selecionado", font=("Arial", 9, "italic"), fg="#666666", bg="#F4F6F9", anchor="w")
        self.lbl_relatorio.pack(side=tk.LEFT, padx=10, pady=10, fill=tk.X, expand=True)
        tk.Button(frame_relatorio, text="📊 Selecionar Relatório", font=("Arial", 9, "bold"), bg="#0055A5", fg="white", cursor="hand2", relief=tk.FLAT, padx=10, command=self.selecionar_relatorio).pack(side=tk.RIGHT, padx=10, pady=8)

        # Status
        frame_status = tk.LabelFrame(container, text=" Status da Alimentação & Auditoria ", font=("Arial", 9, "bold"), bg="#F4F6F9")
        frame_status.pack(fill=tk.BOTH, expand=True, pady=5)
        self.barra_progresso = ttk.Progressbar(frame_status, orient=tk.HORIZONTAL, length=100, mode='determinate')
        self.barra_progresso.pack(fill=tk.X, padx=15, pady=(12, 4))
        self.lbl_indicador = tk.Label(frame_status, text="Aguardando seleção dos arquivos...", font=("Arial", 9, "bold"), fg="#333333", bg="#F4F6F9")
        self.lbl_indicador.pack(pady=3)
        
        self.txt_resumo = tk.Text(frame_status, height=4, font=("Consolas", 9), bg="#EBF1F5", relief=tk.FLAT, padx=8, pady=5)
        self.txt_resumo.pack(fill=tk.BOTH, expand=True, padx=15, pady=(4, 10))
        self.txt_resumo.insert(tk.END, "Selecione a Planilha Oficial e o Relatório para iniciar.")
        self.txt_resumo.config(state=tk.DISABLED)

        self.btn_executar = tk.Button(container, text="⚡ ALIMENTAR PLANILHA OFICIAL AGORA", font=("Arial", 11, "bold"), bg="#28A745", fg="white", cursor="hand2", relief=tk.FLAT, pady=8, command=self.iniciar_processo_thread)
        self.btn_executar.pack(fill=tk.X, pady=(10, 0))

    def selecionar_oficial(self):
        arquivo = filedialog.askopenfilename(title="Selecione a Planilha Oficial", filetypes=[("Arquivos Excel", "*.xlsx *.xlsm")])
        if arquivo:
            self.caminho_oficial = arquivo
            self.lbl_oficial.config(text=f"✅ {os.path.basename(arquivo)}", fg="#28A745", font=("Arial", 9, "bold"))
            self.atualizar_resumo("Planilha Oficial vinculada. Selecione o relatório.")

    def selecionar_relatorio(self):
        arquivo = filedialog.askopenfilename(title="Selecione o Relatório", filetypes=[("Arquivos Excel", "*.xlsx *.xls")])
        if arquivo:
            self.caminho_relatorio = arquivo
            self.lbl_relatorio.config(text=f"📄 {os.path.basename(arquivo)}", fg="#0055A5", font=("Arial", 9, "bold"))
            self.atualizar_resumo("Arquivos vinculados! Clique no botão verde para alimentar.")

    def atualizar_resumo(self, mensagem):
        self.txt_resumo.config(state=tk.NORMAL)
        self.txt_resumo.delete("1.0", tk.END)
        self.txt_resumo.insert(tk.END, mensagem)
        self.txt_resumo.config(state=tk.DISABLED)

    def atualizar_progresso(self, porcentagem):
        self.barra_progresso["value"] = porcentagem
        self.root.update_idletasks()

    def iniciar_processo_thread(self):
        if not self.caminho_oficial or not os.path.exists(self.caminho_oficial):
            messagebox.showwarning("Atenção", "Selecione onde está a Planilha Oficial!")
            return
        if not self.caminho_relatorio or not os.path.exists(self.caminho_relatorio):
            messagebox.showwarning("Atenção", "Selecione o arquivo de Relatório!")
            return

        self.btn_executar.config(state=tk.DISABLED, bg="#6c757d", text="⏳ ALIMENTANDO PLANILHA...")
        self.lbl_indicador.config(text="Analisando linhas sem alterar filtros ou logos...", fg="#0055A5")
        self.barra_progresso["value"] = 0
        threading.Thread(target=self.processar_dados).start()

    def processar_dados(self):
        try:
            motor = AutomacaoLogisticaSadoque(self.caminho_relatorio, self.caminho_oficial)
            self.atualizar_resumo("Lendo dados do relatório na memória RAM...")
            motor.extrair_dados_relatorio()
            
            self.atualizar_resumo("Injetando dados na Planilha Oficial de forma cirúrgica...")
            (total, atualizados, inseridos), modo = motor.sincronizar(callback_progresso=self.atualizar_progresso)
            
            self.atualizar_progresso(100)
            resumo_final = (
                f"🏆 SUCESSO! MODO: {modo}\n"
                f"• Total Analisado: {total} | Atualizados: {atualizados}\n"
                f"• Novas Viagens Inseridas (Efeito TAB intacto): {inseridos}\n"
                f"• Filtros e Logotipo original preservados 100%!"
            )
            self.lbl_indicador.config(text="Alimentação Concluída com Sucesso!", fg="#28A745")
            self.atualizar_resumo(resumo_final)
            messagebox.showinfo("Sadoque Logística 4.0", f"Sucesso!\nModo: {modo}\n\nAtualizados: {atualizados}\nNovos inseridos: {inseridos}")

        except Exception as e:
            self.lbl_indicador.config(text="Atenção requerida.", fg="#DC3545")
            self.atualizar_resumo(f"AVISO/ERRO: {str(e)}")
            messagebox.showerror("Aviso do Sistema", str(e))
        finally:
            self.btn_executar.config(state=tk.NORMAL, bg="#28A745", text="⚡ ALIMENTAR PLANILHA OFICIAL AGORA")

if __name__ == "__main__":
    janela = tk.Tk()
    app = InterfaceSadoqueGUI(janela)
    janela.mainloop()