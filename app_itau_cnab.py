import os
import sys
import threading
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox, ttk
from PIL import Image

import empresa_manager
import modelo_excel
import cnab240_itau
import validador_fiscal

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

def caminho_recurso(nome_arquivo):
    try:
        base = sys._MEIPASS
    except AttributeError:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, nome_arquivo)


class JanelaGerenciarEmpresas(ctk.CTkToplevel):
    def __init__(self, parent, on_update_callback):
        super().__init__(parent)
        self.title("Gerenciamento de Empresas / Contas Itaú")
        self.geometry("620x720")
        self.resizable(False, False)
        self.parent = parent
        self.on_update_callback = on_update_callback

        # Manter foco
        self.attributes('-topmost', True)

        self.criar_widgets()
        self.carregar_lista_empresas()

    def criar_widgets(self):
        container = ctk.CTkFrame(self, corner_radius=15, fg_color=("#F3F4F6", "#1F2937"))
        container.pack(fill="both", expand=True, padx=20, pady=20)

        ctk.CTkLabel(
            container, 
            text="Cadastro de Empresas (Itaú SISPAG)", 
            font=("Segoe UI", 18, "bold")
        ).pack(pady=(10, 15))

        # Seletor para editar existente ou criar nova
        frame_sel = ctk.CTkFrame(container, fg_color="transparent")
        frame_sel.pack(fill="x", padx=15, pady=(0, 10))

        ctk.CTkLabel(frame_sel, text="Empresas Salvas:", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(0, 10))
        self.combo_empresas = ctk.CTkComboBox(
            frame_sel, 
            values=["Nova Empresa"], 
            command=self.ao_selecionar_empresa,
            width=280
        )
        self.combo_empresas.pack(side="left")

        self.btn_excluir = ctk.CTkButton(
            frame_sel, 
            text="Excluir", 
            command=self.excluir_empresa_atual,
            fg_color="#EF4444", 
            hover_color="#DC2626", 
            width=80
        )
        self.btn_excluir.pack(side="right")

        # Formulário em ScrollableFrame
        self.scroll = ctk.CTkScrollableFrame(container, height=480, fg_color=("#FFFFFF", "#111827"))
        self.scroll.pack(fill="both", expand=True, padx=10, pady=10)

        # Campos
        self.entries = {}
        campos = [
            ("id_apelido", "Identificador / Apelido (ex: Matriz SP):"),
            ("razao_social", "Razão Social (até 30 caracteres):"),
            ("tipo_inscricao", "Tipo de Inscrição (CNPJ ou CPF):"),
            ("documento", "CNPJ ou CPF (apenas números):"),
            ("agencia", "Agência Itaú (sem dígito):"),
            ("conta", "Conta Corrente Itaú (sem dígito):"),
            ("dac", "Dígito Verificador (DAC da conta):"),
            ("endereco", "Endereço / Logradouro:"),
            ("numero", "Número:"),
            ("complemento", "Complemento:"),
            ("cidade", "Cidade:"),
            ("cep", "CEP (8 dígitos):"),
            ("estado", "Estado UF (ex: SP):"),
        ]

        for k, label_text in campos:
            f = ctk.CTkFrame(self.scroll, fg_color="transparent")
            f.pack(fill="x", pady=4)
            ctk.CTkLabel(f, text=label_text, font=("Segoe UI", 11), width=230, anchor="w").pack(side="left")
            
            if k == "tipo_inscricao":
                ent = ctk.CTkComboBox(f, values=["CNPJ", "CPF"], width=280)
                ent.set("CNPJ")
            else:
                ent = ctk.CTkEntry(f, width=280, placeholder_text=label_text.split("(")[0].strip())
            ent.pack(side="right")
            self.entries[k] = ent

        # Botão Salvar
        btn_salvar = ctk.CTkButton(
            container, 
            text="💾 Salvar Empresa", 
            command=self.salvar_empresa,
            font=("Segoe UI", 14, "bold"),
            fg_color="#10B981", 
            hover_color="#059669",
            height=40
        )
        btn_salvar.pack(fill="x", padx=15, pady=(10, 5))

    def carregar_lista_empresas(self):
        empresas = empresa_manager.carregar_empresas()
        nomes = ["Nova Empresa"] + list(empresas.keys())
        self.combo_empresas.configure(values=nomes)
        if len(nomes) > 1:
            self.combo_empresas.set(nomes[1])
            self.preencher_formulario(empresas[nomes[1]])
        else:
            self.combo_empresas.set("Nova Empresa")
            self.limpar_formulario()

    def ao_selecionar_empresa(self, escolha):
        if escolha == "Nova Empresa":
            self.limpar_formulario()
            self.btn_excluir.configure(state="disabled")
        else:
            empresas = empresa_manager.carregar_empresas()
            if escolha in empresas:
                self.preencher_formulario(empresas[escolha])
                self.btn_excluir.configure(state="normal")

    def limpar_formulario(self):
        for k, widget in self.entries.items():
            if isinstance(widget, ctk.CTkComboBox):
                widget.set("CNPJ")
            else:
                widget.delete(0, "end")

    def preencher_formulario(self, dados):
        self.limpar_formulario()
        for k, widget in self.entries.items():
            val = dados.get(k, "")
            if isinstance(widget, ctk.CTkComboBox):
                widget.set(val if val else "CNPJ")
            else:
                widget.insert(0, str(val))

    def salvar_empresa(self):
        id_apelido = self.entries["id_apelido"].get().strip()
        if not id_apelido:
            messagebox.showwarning("Aviso", "Informe um apelido / identificador para a empresa.", parent=self)
            return

        dados = {k: widget.get().strip() for k, widget in self.entries.items()}
        
        # Validação de campos obrigatórios
        if not dados["documento"] or not dados["agencia"] or not dados["conta"]:
            messagebox.showwarning("Aviso", "Preencha ao menos CNPJ/CPF, Agência e Conta Corrente.", parent=self)
            return

        # Validação do Dígito Verificador do CNPJ/CPF da empresa
        valido, msg = validador_fiscal.validar_documento(dados["documento"])
        if not valido:
            messagebox.showerror("Documento Inválido", f"O CNPJ/CPF da empresa é inválido:\n{msg}\n\nO banco Itaú rejeitará arquivos com documentos inválidos.", parent=self)
            return

        empresa_manager.salvar_empresa(id_apelido, dados)
        messagebox.showinfo("Sucesso", f"Empresa '{id_apelido}' salva com sucesso!", parent=self)
        self.carregar_lista_empresas()
        self.combo_empresas.set(id_apelido)
        self.on_update_callback()

    def excluir_empresa_atual(self):
        escolha = self.combo_empresas.get()
        if escolha == "Nova Empresa":
            return
        if messagebox.askyesno("Confirmar Exclusão", f"Deseja realmente excluir a empresa '{escolha}'?", parent=self):
            empresa_manager.excluir_empresa(escolha)
            self.carregar_lista_empresas()
            self.on_update_callback()


class AppCNAB(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Itaú SISPAG - Gerador CNAB 240 PIX")
        self.geometry("740x880")
        self.resizable(False, False)

        self.set_icon(caminho_recurso("logo.ico"))

        self.caminho_planilha = None
        self.df_carregado = None
        self.empresa_selecionada = None

        self.criar_layout()
        self.atualizar_combo_empresas_principal()

    def set_icon(self, path):
        try:
            if os.path.exists(path):
                self.iconbitmap(path)
        except Exception as e:
            print("Erro ao carregar icone:", e)

    def criar_layout(self):
        # Frame Principal com visual idêntico ao leitor_pdfv2
        self.frame = ctk.CTkFrame(self, corner_radius=20, fg_color=("white", "#1E1E1E"))
        self.frame.pack(fill="both", expand=True, padx=20, pady=20)

        # Logos lado a lado (Russi Acessórios e Itaú)
        try:
            frame_logos = ctk.CTkFrame(self.frame, fg_color="transparent")
            frame_logos.pack(pady=(12, 8))

            caminho_logo_russi = caminho_recurso("logo.png")
            if os.path.exists(caminho_logo_russi):
                img_russi = ctk.CTkImage(
                    light_image=Image.open(caminho_logo_russi),
                    dark_image=Image.open(caminho_logo_russi),
                    size=(130, 130)
                )
                self.label_russi = ctk.CTkLabel(frame_logos, image=img_russi, text="")
                self.label_russi.pack(side="left", padx=18)

            caminho_logo_itau = caminho_recurso("logo_itau.png")
            if not os.path.exists(caminho_logo_itau):
                # Fallback caso tenha mantido o nome original
                for f in os.listdir(os.path.dirname(os.path.abspath(__file__))):
                    if "ita" in f.lower() and f.endswith(".png"):
                        caminho_logo_itau = caminho_recurso(f)
                        break

            if os.path.exists(caminho_logo_itau):
                img_itau = ctk.CTkImage(
                    light_image=Image.open(caminho_logo_itau),
                    dark_image=Image.open(caminho_logo_itau),
                    size=(125, 125)
                )
                self.label_itau = ctk.CTkLabel(frame_logos, image=img_itau, text="")
                self.label_itau.pack(side="left", padx=18)
        except Exception as e:
            print("Erro ao carregar logotipos:", e)

        # Título e Subtítulo
        self.label_titulo = ctk.CTkLabel(
            self.frame,
            text="Gerador CNAB 240 Itaú (PIX)",
            font=("Segoe UI", 24, "bold")
        )
        self.label_titulo.pack()

        self.label_sub = ctk.CTkLabel(
            self.frame,
            text="Carregue sua planilha Excel para gerar a remessa de pagamentos PIX\ncompatível com o Itaú SISPAG CNAB 240.",
            font=("Segoe UI", 13),
            justify="center",
            text_color="gray"
        )
        self.label_sub.pack(pady=(5, 15))

        # Card de Seleção da Empresa
        frame_empresa = ctk.CTkFrame(self.frame, corner_radius=12, fg_color=("#F3F4F6", "#262626"))
        frame_empresa.pack(fill="x", padx=30, pady=(0, 15))

        f_emp_inner = ctk.CTkFrame(frame_empresa, fg_color="transparent")
        f_emp_inner.pack(fill="x", padx=15, pady=10)

        ctk.CTkLabel(f_emp_inner, text="🏢 Empresa Pagadora:", font=("Segoe UI", 13, "bold")).pack(side="left", padx=(0, 10))
        
        self.combo_empresa_ativa = ctk.CTkComboBox(
            f_emp_inner,
            values=["Nenhuma cadastrada"],
            command=self.ao_trocar_empresa_ativa,
            width=280
        )
        self.combo_empresa_ativa.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.btn_gerenciar_emp = ctk.CTkButton(
            f_emp_inner,
            text="⚙️ Configurar",
            command=self.abrir_gerenciar_empresas,
            width=110,
            fg_color="#4B5563",
            hover_color="#374151"
        )
        self.btn_gerenciar_emp.pack(side="right")

        # Botões de Ação
        btn_frame = ctk.CTkFrame(self.frame, fg_color="transparent")
        btn_frame.pack(fill="x", padx=30, pady=5)

        self.btn_modelo = ctk.CTkButton(
            btn_frame,
            text="📥 Baixar Planilha Modelo (.xlsx)",
            command=self.baixar_planilha_modelo,
            width=320,
            height=44,
            font=("Segoe UI", 14, "bold"),
            corner_radius=12,
            fg_color="#2563EB",
            hover_color="#1D4ED8"
        )
        self.btn_modelo.pack(side="left", padx=(0, 10), fill="x", expand=True)

        self.btn_carregar = ctk.CTkButton(
            btn_frame,
            text="📂 Selecionar Planilha Excel",
            command=self.selecionar_planilha,
            width=320,
            height=44,
            font=("Segoe UI", 14, "bold"),
            corner_radius=12,
            fg_color="#4B5563",
            hover_color="#374151"
        )
        self.btn_carregar.pack(side="right", padx=(10, 0), fill="x", expand=True)

        # Botão Executar / Gerar Remessa
        self.btn_executar = ctk.CTkButton(
            self.frame,
            text="▶ Gerar Arquivo CNAB 240 (.txt)",
            command=self.executar_geracao_remessa,
            width=650,
            height=48,
            font=("Segoe UI", 15, "bold"),
            corner_radius=12,
            fg_color="#10B981",
            hover_color="#059669"
        )
        self.btn_executar.pack(padx=30, pady=(15, 10))

        # Status & Barra de Progresso
        self.label_status = ctk.CTkLabel(
            self.frame,
            text="● Aguardando seleção da planilha...",
            font=("Segoe UI", 13),
            text_color="#8A8A8A"
        )
        self.label_status.pack(pady=(5, 5))

        self.progressbar = ctk.CTkProgressBar(self.frame, width=500, height=14, corner_radius=10)
        self.progressbar.set(0)
        self.progressbar.pack(pady=(0, 10))

        # Caixa de Resumo / Logs
        self.txt_log = ctk.CTkTextbox(
            self.frame,
            height=130,
            corner_radius=10,
            font=("Consolas", 11),
            fg_color=("#F3F4F6", "#141414")
        )
        self.txt_log.pack(fill="x", padx=30, pady=(5, 10))
        self.log_msg("Sistema inicializado. Selecione ou cadastre uma empresa e carregue sua planilha.")

        # Rodapé
        self.frame_rodape = ctk.CTkFrame(self.frame, fg_color="transparent")
        self.frame_rodape.pack(side="bottom", fill="x", pady=(5, 10))

        self.separador = ctk.CTkFrame(self.frame_rodape, height=1, fg_color="#374151")
        self.separador.pack(fill="x", padx=50, pady=(0, 8))

        self.footer = ctk.CTkLabel(
            self.frame_rodape,
            text="Desenvolvido por Siebra Tech | Itaú SISPAG PIX CNAB240 • © 2026",
            font=("Segoe UI", 11),
            text_color="#8A8A8A"
        )
        self.footer.pack()

    def log_msg(self, msg):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"> {msg}\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def abrir_gerenciar_empresas(self):
        JanelaGerenciarEmpresas(self, self.atualizar_combo_empresas_principal)

    def atualizar_combo_empresas_principal(self):
        empresas = empresa_manager.carregar_empresas()
        nomes = list(empresas.keys())
        if nomes:
            self.combo_empresa_ativa.configure(values=nomes)
            if not self.empresa_selecionada or self.empresa_selecionada not in empresas:
                self.empresa_selecionada = nomes[0]
            self.combo_empresa_ativa.set(self.empresa_selecionada)
        else:
            self.combo_empresa_ativa.configure(values=["Nenhuma cadastrada"])
            self.combo_empresa_ativa.set("Nenhuma cadastrada")
            self.empresa_selecionada = None

    def ao_trocar_empresa_ativa(self, escolha):
        if escolha != "Nenhuma cadastrada":
            self.empresa_selecionada = escolha
            self.log_msg(f"Empresa ativa selecionada: {escolha}")

    def baixar_planilha_modelo(self):
        caminho_salvar = filedialog.asksaveasfilename(
            title="Salvar Planilha Modelo",
            defaultextension=".xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")],
            initialfile="modelo_pagamentos_pix_itau.xlsx"
        )
        if not caminho_salvar:
            return

        try:
            modelo_excel.gerar_planilha_modelo(caminho_salvar, incluir_exemplos=True)
            self.log_msg(f"Planilha modelo salva com sucesso em: {caminho_salvar}")
            messagebox.showinfo("Sucesso", f"Planilha modelo gerada com sucesso!\n\nSalva em:\n{caminho_salvar}")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível gerar a planilha modelo:\n{str(e)}")

    def selecionar_planilha(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha preenchida",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if not caminho:
            return

        try:
            # Ler aba padrão ou a primeira, forçando colunas numéricas de identificação como string
            dtype_cols = {
                "DOCUMENTO_FAVORECIDO": str,
                "CHAVE_PIX": str,
                "BANCO_FAVORECIDO": str,
                "AGENCIA_FAVORECIDO": str,
                "CONTA_FAVORECIDO": str,
                "DAC_FAVORECIDO": str,
                "IDENTIFICADOR_PAGTO": str,
            }
            try:
                df = pd.read_excel(caminho, sheet_name="PAGAMENTOS_PIX", dtype=dtype_cols)
            except Exception:
                df = pd.read_excel(caminho, dtype=dtype_cols)

            # Validar se colunas essenciais existem
            colunas_obrigatorias = ["NOME_FAVORECIDO", "DOCUMENTO_FAVORECIDO", "VALOR"]
            faltantes = [c for c in colunas_obrigatorias if c not in df.columns]
            if faltantes:
                messagebox.showerror(
                    "Formato Inválido", 
                    f"A planilha selecionada não possui as colunas necessárias:\n{', '.join(faltantes)}\n\nUse a planilha modelo fornecida pelo botão 'Baixar Planilha Modelo'."
                )
                return

            self.caminho_planilha = caminho
            self.df_carregado = df
            nome_arq = os.path.basename(caminho)

            total_linhas = len(df)
            self.label_status.configure(
                text=f"{total_linhas} lançamentos carregados de '{nome_arq}'. Pronto!",
                text_color="#10B981"
            )
            self.log_msg(f"Planilha '{nome_arq}' carregada com {total_linhas} linhas de pagamento.")
            self.progressbar.set(0.3)
        except Exception as e:
            messagebox.showerror("Erro ao ler planilha", f"Erro: {str(e)}")
            self.label_status.configure(text="Erro ao carregar planilha.", text_color="#EF4444")

    def executar_geracao_remessa(self):
        if not self.empresa_selecionada or self.empresa_selecionada == "Nenhuma cadastrada":
            messagebox.showwarning("Aviso", "Cadastre e selecione uma empresa pagadora antes de gerar a remessa.")
            return

        if self.df_carregado is None or len(self.df_carregado) == 0:
            messagebox.showwarning("Aviso", "Selecione uma planilha preenchida para gerar o CNAB 240.")
            return

        empresas = empresa_manager.carregar_empresas()
        dados_empresa = empresas.get(self.empresa_selecionada)
        if not dados_empresa:
            messagebox.showerror("Erro", "Dados da empresa selecionada não foram encontrados.")
            return

        # Escolher onde salvar o arquivo CNAB 240 .txt
        pasta_padrao = os.path.dirname(self.caminho_planilha) if self.caminho_planilha else os.getcwd()
        caminho_txt = filedialog.asksaveasfilename(
            title="Salvar Arquivo de Remessa CNAB 240",
            defaultextension=".txt",
            filetypes=[("Arquivo de Remessa TXT", "*.txt"), ("Todos os Arquivos", "*.*")],
            initialdir=pasta_padrao,
            initialfile=f"REMESSA_PIX_{dados_empresa.get('agencia','')}_{dados_empresa.get('conta','')}.txt"
        )
        if not caminho_txt:
            return

        self.progressbar.set(0.6)
        self.label_status.configure(text="Gerando remessa CNAB 240...", text_color="#F59E0B")
        self.update()

        try:
            pagamentos = self.df_carregado.to_dict(orient="records")

            # Validação prévia de cada lançamento da planilha
            erros_validacao = []
            for idx, p in enumerate(pagamentos, start=2): # Linha 2 do Excel (linha 1 é cabeçalho)
                # 1. Validação do Documento (CPF / CNPJ)
                doc = str(p.get("DOCUMENTO_FAVORECIDO", "")).strip()
                valido, msg_doc = validador_fiscal.validar_documento(doc)
                if not valido:
                    erros_validacao.append(f"Linha {idx} ({p.get('NOME_FAVORECIDO', 'Sem nome')}): {msg_doc} [Doc: {doc}]")

                # 2. Validação do Tipo de Chave e Chave Pix
                tipo_chave_raw = str(p.get("TIPO_CHAVE_PIX", "")).strip()
                tipo_norm = cnab240_itau.identificar_tipo_chave(tipo_chave_raw)
                chave_val = str(p.get("CHAVE_PIX", "")).strip() if p.get("CHAVE_PIX") is not None else ""

                if not tipo_chave_raw:
                    erros_validacao.append(f"Linha {idx}: Campo 'TIPO_CHAVE_PIX' está vazio.")
                elif tipo_norm not in ["CPF_CNPJ", "EMAIL", "TELEFONE", "CHAVE_ALEATORIA", "DADOS_BANCARIOS"]:
                    erros_validacao.append(f"Linha {idx}: Tipo de chave '{tipo_chave_raw}' não reconhecido.")
                elif tipo_norm != "DADOS_BANCARIOS" and not chave_val:
                    erros_validacao.append(f"Linha {idx}: Chave PIX não informada para o tipo '{tipo_chave_raw}'.")
                elif tipo_norm == "DADOS_BANCARIOS":
                    if not p.get("BANCO_FAVORECIDO") or not p.get("AGENCIA_FAVORECIDO") or not p.get("CONTA_FAVORECIDO"):
                        erros_validacao.append(f"Linha {idx}: Para DADOS_BANCARIOS, Banco, Agência e Conta são obrigatórios.")

                # 3. Validação do Valor
                val = p.get("VALOR", 0)
                try:
                    val_clean = str(val).replace("R$", "").replace(" ", "").strip()
                    if "," in val_clean and "." in val_clean:
                        val_clean = val_clean.replace(".", "").replace(",", ".")
                    elif "," in val_clean:
                        val_clean = val_clean.replace(",", ".")
                    v_float = float(val_clean)
                    if v_float <= 0:
                        erros_validacao.append(f"Linha {idx}: Valor deve ser maior que zero [Valor: {val}]")
                    elif v_float > 999999999.99:
                        erros_validacao.append(f"Linha {idx}: Valor excede o limite máximo permitido pelo Itaú (R$ 999.999.999,99)")
                except Exception:
                    erros_validacao.append(f"Linha {idx}: Valor monetário inválido [Valor: {val}]")

            if erros_validacao:
                msg_alerta = f"Foram encontrados {len(erros_validacao)} erro(s) na planilha:\n\n"
                msg_alerta += "\n".join(erros_validacao[:8])
                if len(erros_validacao) > 8:
                    msg_alerta += f"\n... e mais {len(erros_validacao) - 8} erro(s)."
                msg_alerta += "\n\nDeseja cancelar para corrigir a planilha antes de gerar o arquivo?"
                
                resp = messagebox.askyesno("Erros de Validação Encontrados", msg_alerta + "\n\n(Sim = Cancelar e Corrigir / Não = Gerar assim mesmo)", icon="warning")
                if resp:
                    self.progressbar.set(0)
                    self.label_status.configure(text="Geração cancelada para correção da planilha.", text_color="#EF4444")
                    for e in erros_validacao:
                        self.log_msg(f"ALERTA: {e}")
                    return

            sucesso, info = cnab240_itau.gerar_cnab240_pix(dados_empresa, pagamentos, caminho_txt)

            self.progressbar.set(1.0)
            self.label_status.configure(
                text=f"Remessa CNAB gerada com sucesso! ({info['total_pagamentos']} pagamentos)",
                text_color="#10B981"
            )
            self.log_msg(f"Arquivo gerado: {caminho_txt}")
            self.log_msg(f"Total de pagamentos: {info['total_pagamentos']} | Total linhas CNAB: {info['total_linhas']}")
            self.log_msg(f"Valor total da remessa: R$ {info['valor_total']:,.2f}")

            messagebox.showinfo(
                "Remessa Gerada!", 
                f"Arquivo CNAB 240 gerado com sucesso para o Itaú SISPAG!\n\n"
                f"• Pagamentos incluídos: {info['total_pagamentos']}\n"
                f"• Valor Total: R$ {info['valor_total']:,.2f}\n"
                f"• Total de Linhas: {info['total_linhas']}\n\n"
                f"Arquivo:\n{caminho_txt}"
            )
        except Exception as e:
            self.progressbar.set(0)
            self.label_status.configure(text="Erro ao gerar remessa CNAB.", text_color="#EF4444")
            self.log_msg(f"ERRO: {str(e)}")
            messagebox.showerror("Erro na geração", f"Não foi possível gerar a remessa CNAB:\n{str(e)}")


if __name__ == "__main__":
    app = AppCNAB()
    app.mainloop()
