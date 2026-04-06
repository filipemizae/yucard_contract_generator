import tkinter as tk
from tkinter import *
from tkinter import ttk, messagebox
import tkinter.font as tkFont
from tkinter import PhotoImage
from PIL import Image, ImageTk
from docx import Document
from docx2pdf import convert
import win32print
import win32api
import os
import requests
import pyttsx3
from ui_functions import consulta_cnpj
import ttkbootstrap as tb
from ttkbootstrap.constants import *


class AplicativoContrato:
    def __init__(self, root):
        self.root = root
        self.root.title("Gerar contrato YUCARD")

        width_window = 400
        heigth_window = 500

        width_screen = root.winfo_screenwidth()
        heigth_screen = root.winfo_screenheight()

        xposition = (width_screen - width_window) // 2
        yposition = (heigth_screen - heigth_window) // 2


        self.root.geometry(f"{width_window}x{heigth_window}+{xposition}+{yposition}")

        # Bloquear redimensionamento em ambas as direções
        root.resizable(False, False)

        # Frame para conter o Canvas e os campos de entrada
        self.entry_frame = ttk.Frame(root)
        self.entry_frame.pack(fill="both", expand=True)

        # Canvas para conter os campos de entrada
        self.canvas = tk.Canvas(self.entry_frame)
        self.canvas.pack(side="left", fill="both", expand=True)

        # Configurar barra de rolagem para o Canvas
        scrollbar = ttk.Scrollbar(self.entry_frame, orient="vertical", command=self.canvas.yview)
        scrollbar.pack(side="right", fill="y")
        self.canvas.configure(yscrollcommand=scrollbar.set)

        # Frame dentro do Canvas para os campos de entrada
        self.entry_frame_inside_canvas = ttk.Frame(self.canvas)
        self.canvas.create_window((0, 0), window=self.entry_frame_inside_canvas, anchor="nw")

        

        # Carregar a imagem e redimensioná-la para 40x40
        audio = Image.open("audio.png")
        self.btn_audio = ImageTk.PhotoImage(audio)

        # Carregar a imagem e redimensioná-la para 40x40
        audio_off = Image.open("audio_off.png")
        self.btn_audio_off = ImageTk.PhotoImage(audio_off)

        # Inicializa o estado do botão de áudio como ativado
        self.audio_ativo = True

        self.btnAudio = Button(root, image=self.btn_audio, bd=0, bg='#3763AF', command=self.toggle_audio)
        self.btnAudio.pack(pady=(10, 0))


        # Carregar a imagem e redimensioná-la para 40x40
        self.logo = Image.open("yucard.png")
        self.logo = self.logo.resize((135, 60)) # Usar Image.ANTIALIAS para antialiasing
        self.logo = ImageTk.PhotoImage(self.logo)

        # Exibir a imagem em um widget Label
        self.logo_label = ttk.Label(self.entry_frame_inside_canvas, image=self.logo)
        self.logo_label.pack(pady=20, padx=(75, 0), anchor="center")

        # Campos de entrada para os dados do primeiro material
        self.create_input_fields()

        # Configurar o redimensionamento do Canvas
        self.entry_frame_inside_canvas.bind("<Configure>", self.on_frame_configure)

        style = ttk.Style()
        style.configure('TButton', font =
               ('Ubuntu', 12, 'bold'),
                    borderwidth = '0', background='#3763AF', foreground='#3763AF', padding = '20px, 5px', focuscolor = '#0063b1')
        
        style.configure('custom.TButton', background='red', foreground='white', font=('Ubuntu', 24), )

        # Carregando a imagem
        img_cn = Image.open("btn_consultar_cnpj.png")
        img_cn = img_cn.resize((150, 75))
        self.btn_img_cn = ImageTk.PhotoImage(img_cn)

        self.btnConsultarCnpj = Button(root,image=self.btn_img_cn, bd=0, command=self.consultar_cnpj, relief=GROOVE,bg='#3763AF')
        self.btnConsultarCnpj.pack(side="left", pady=10, padx=(35, 0))


        # # Botão para consultar o CNPJ
        # ttk.Button(root, text="Consultar CNPJ", command=self.consultar_cnpj).pack(pady=20, padx=30)


        # Carregando a imagem
        img_gc = Image.open("btn_gerar_contrato.png")
        img_gc = img_gc.resize((150, 75))
        self.btn_img_gc = ImageTk.PhotoImage(img_gc)
        
        self.btnRedondo = Button(root,image=self.btn_img_gc,bd=0, command=lambda: self.criar_contrato("pasta_cliente"), relief=GROOVE,bg='#3763AF')
        self.btnRedondo.pack(side="right", pady=10, padx=(0, 35))

        # # Botão para criar relatório
        # ttk.Button(root, text="Gerar Contrato", command=self.criar_contrato).pack(pady=20)

        # Vincular evento de roda do mouse ao Canvas
        self.canvas.bind("<MouseWheel>", self.on_mousewheel)

    # Função para falar uma mensagem de texto
    def falar_mensagem(self, mensagem):
        if self.audio_ativo:
            engine = pyttsx3.init()
            engine.say(mensagem)
            engine.runAndWait()

    # Função para alternar o áudio (ativado/desativado)
    def toggle_audio(self):
        self.audio_ativo = not self.audio_ativo
        if self.audio_ativo:
            self.falar_mensagem("Áudio ativado!")
            self.btnAudio.config(image=self.btn_audio)  # Ativado
        else:
            self.btnAudio.config(image=self.btn_audio_off)     # Desativado

    # Função para formatar o CNPJ conforme o usuário digita
    def formatar_cnpj(self, event):
        cnpj = self.cnpj_emp_entry.get()
        # Remover todos os caracteres não numéricos
        cnpj = ''.join(filter(str.isdigit, cnpj))
        # Converter para apenas números
        self.cnpj_emp_entry.delete(0, tk.END)
        self.cnpj_emp_entry.insert(0, cnpj)

    def on_mousewheel(self, event):
        # Deslocar a visualização do Canvas dependendo da direção da roda do mouse
        if event.delta < 0:
            self.canvas.yview_scroll(1, "units")
        else:
            self.canvas.yview_scroll(-1, "units")
        

    def on_frame_configure(self, event):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))


    def create_input_fields(self):

        # Campo de entrada para o CNPJ com máscara
        ttk.Label(self.entry_frame_inside_canvas, text="CNPJ da empresa:").pack(fill="x", padx=(80, 0), pady=(5))
        self.cnpj_emp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.cnpj_emp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))
        # Vincular a função de formatação ao evento de entrada
        self.cnpj_emp_entry.bind("<KeyRelease>", self.formatar_cnpj)

        # Outros campos de entrada...
        ttk.Label(self.entry_frame_inside_canvas, text="Razão Social:").pack(fill="x", padx=(80, 0), pady=(5))
        self.razao_social_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.razao_social_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        # Adicione os campos adicionais aqui
        ttk.Label(self.entry_frame_inside_canvas, text="Endereço Fiscal do Local:").pack(fill="x", padx=(80, 0), pady=(10))
        self.endereco_fiscal_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.endereco_fiscal_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Número do Local:").pack(fill="x", padx=(80, 0), pady=(5))
        self.num_local_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.num_local_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Bairro:").pack(fill="x", padx=(80, 0), pady=(5))
        self.bairro_emp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.bairro_emp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Complemento:").pack(fill="x", padx=(80, 0), pady=(5))
        self.complemento_emp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.complemento_emp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="CEP:").pack(fill="x", padx=(80, 0), pady=(5))
        self.cep_emp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.cep_emp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))
        
        ttk.Label(self.entry_frame_inside_canvas, text="Nome Fantasia:").pack(fill="x", padx=(80, 0), pady=(5))
        self.nome_fantasia_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.nome_fantasia_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Contato do Financeiro FONE/E-MAIL:").pack(fill="x", padx=(80, 0), pady=(5))
        self.contato_financeiro_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.contato_financeiro_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Representante legal/signatário:").pack(fill="x", padx=(80, 0), pady=(5))
        self.representante_legal_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.representante_legal_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="CPF do Representante:").pack(fill="x", padx=(80, 0), pady=(5))
        self.cpf_rep_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.cpf_rep_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Documento do Representante:").pack(fill="x", padx=(80, 0), pady=(5))
        self.num_documento_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.num_documento_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Emissor:").pack(fill="x", padx=(80, 0), pady=(5))
        self.cod_emissor_rep_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.cod_emissor_rep_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Contato Fone/Whatsapp do Representante:").pack(fill="x", padx=(80, 0), pady=(5))
        self.contato_fon_whats_rep_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.contato_fon_whats_rep_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="E-mail do Representante:").pack(fill="x", padx=(80, 0), pady=(5))
        self.contato_email_rep_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.contato_email_rep_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Responsável Setor:").pack(fill="x", padx=(80, 0), pady=(5))
        self.setor_resp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.setor_resp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="CPF do responsável:").pack(fill="x", padx=(80, 0), pady=(5))
        self.cpf_resp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.cpf_resp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Documento do Responsável:").pack(fill="x", padx=(80, 0), pady=(5))
        self.doc_resp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.doc_resp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Emissor:").pack(fill="x", padx=(80, 0), pady=(5))
        self.cod_emissor_resp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.cod_emissor_resp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Contato Fone/Whatsapp Responsável:").pack(fill="x", padx=(80, 0), pady=(5))
        self.contato_fon_whats_resp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.contato_fon_whats_resp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="E-mail do Responsável:").pack(fill="x", padx=(80, 0), pady=(5))
        self.contato_email_resp_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.contato_email_resp_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        # Criar as opções para o combobox
        modalidades = ["PRÉ-PAGO", "PÓS-PAGO"]

        # Criar o rótulo
        ttk.Label(self.entry_frame_inside_canvas, text="Modalidade pagamento:").pack(fill="x", padx=(80, 0), pady=(5))

        # Criar o combobox com as opções pré-definidas
        self.modalidade_pgto_combobox = ttk.Combobox(self.entry_frame_inside_canvas, values=modalidades, state="readonly")
        self.modalidade_pgto_combobox.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        
        # Texto padrão para o prazo do contrato
        TEXTO_PADRAO = "12 (DOZE) MESES, PODENDO SER RENOVADO AUTOMATICAMENTE APÓS ESTE PRAZO."

        # Criar o rótulo
        ttk.Label(self.entry_frame_inside_canvas, text="Prazo do contrato:").pack(fill="x", padx=(80, 0), pady=(5))

        # Criar o campo de entrada com o texto padrão
        self.prazo_contrato_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.prazo_contrato_entry.insert(0, TEXTO_PADRAO)
        self.prazo_contrato_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        # Função para formatar a entrada como moeda brasileira
        def formatar_moeda(valor):
            try:
                # Converter valor para float
                valor_float = float(valor)

                # Formatar valor como moeda brasileira
                valor_formatado = "R$ {:,.2f}".format(valor_float).replace(',', 'X').replace('.', ',').replace('X', '.')

                return valor_formatado
            except ValueError:
                return valor

        # Função para chamar a formatação quando a entrada perde o foco
        def formatar_entrada(event):
            valor = self.vlr_mensal_entry.get()
            valor_formatado = formatar_moeda(valor)
            self.vlr_mensal_entry.delete(0, tk.END)
            self.vlr_mensal_entry.insert(0, valor_formatado)

        def calcular_valor_anual(event):

            valor_mensal = float(self.vlr_mensal_entry.get())

            # Calcular o valor anual multiplicando o valor mensal por 12
            valor_anual = valor_mensal * 12

            # Atualizar o campo de entrada do valor anual com o resultado
            self.vlr_anual_entry.delete(0, tk.END)
            self.vlr_anual_entry.insert(0, str(valor_anual))

            valor = self.vlr_mensal_entry.get()
            valor_formatado = formatar_moeda(valor)
            self.vlr_mensal_entry.delete(0, tk.END)
            self.vlr_mensal_entry.insert(0, valor_formatado)
            

        # Criar o rótulo
        ttk.Label(self.entry_frame_inside_canvas, text="Valor mensal estimado com taxa de administração (R$):").pack(pady=(10, 0))

        # Criar a entrada como um atributo da classe
        self.vlr_mensal_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.vlr_mensal_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))
        
        self.vlr_mensal_entry.bind("<FocusOut>", calcular_valor_anual)


        # Função para formatar a entrada como moeda brasileira
        def formatar_moeda(valor):
            try:
                # Converter valor para float
                valor_float = float(valor)

               # Formatar valor como moeda brasileira
                valor_formatado = "R$ {:,.2f}".format(valor_float).replace(',', 'X').replace('.', ',').replace('X', '.')

                return valor_formatado
            except ValueError:
                return valor

        # Função para chamar a formatação quando a entrada perde o foco
        def formatar_entrada(event):
            valor = self.vlr_anual_entry.get()
            valor_formatado = formatar_moeda(valor)
            self.vlr_anual_entry.delete(0, tk.END)
            self.vlr_anual_entry.insert(0, valor_formatado)

        # Criar o rótulo
        ttk.Label(self.entry_frame_inside_canvas, text="Valor anual estimado com taxa de administração (R$):").pack(pady=(10, 0))

        self.vlr_anual_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.vlr_anual_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        # Vincular a função de formatação ao evento de perda de foco
        self.vlr_anual_entry.bind("<FocusIn>", formatar_entrada)

        # Função para atualizar o campo de entrada com as opções selecionadas
        def atualizar_modalidade():
            modalidades_selecionadas = []
            if select_all_var_one.get():
                alimentacao_var.set(True)
                refeicao_var.set(True)
                modalidades_selecionadas.extend(["(X) ALIMENTAÇÃO", "(X) REFEIÇÃO"])
            else:
                if alimentacao_var.get():
                    modalidades_selecionadas.append("(X) ALIMENTAÇÃO")
                if refeicao_var.get():
                    modalidades_selecionadas.append("(X) REFEIÇÃO")
            self.modalidade_pat_entry.delete(0, 'end')  # Limpar o campo de entrada
            self.modalidade_pat_entry.insert(0, ' '.join(modalidades_selecionadas))

        # Criar as variáveis de controle para os botões de seleção
        alimentacao_var = tk.BooleanVar()
        refeicao_var = tk.BooleanVar()
        select_all_var_one = tk.BooleanVar()

        # Criar o rótulo
        ttk.Label(self.entry_frame_inside_canvas, text="Modalidade do PAT:").pack(fill="x", padx=(140, 0), pady=(5))

        # Criar os botões de seleção
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Alimentação", variable=alimentacao_var, command=atualizar_modalidade).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Refeição", variable=refeicao_var, command=atualizar_modalidade).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Selecionar todas", variable=select_all_var_one, command=atualizar_modalidade).pack(fill="x", padx=(140, 0), pady=(5))

        # Campo de entrada para mostrar as modalidades selecionadas
        self.modalidade_pat_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.modalidade_pat_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        def atualizar_outras_modalidades():
            modalidades_selecionadas = []
            if select_all_var_two.get():
                mobilidade_var.set(True)
                saude_var.set(True)
                educacao_var.set(True)
                cultura_var.set(True)
                premiacao_var.set(True)
                modalidades_selecionadas.extend(["(X) MOBILIDADE", "(X) SAÚDE", "(X) EDUCAÇÃO", "(X) CULTURA", "(X) PREMIAÇÃO"])
            else:
                if mobilidade_var.get():
                    modalidades_selecionadas.append("(X) MOBILIDADE")
                if saude_var.get():
                    modalidades_selecionadas.append("(X) SAÚDE")
                if educacao_var.get():
                    modalidades_selecionadas.append("(X) EDUCAÇÃO")
                if cultura_var.get():
                    modalidades_selecionadas.append("(X) CULTURA")
                if premiacao_var.get():
                    modalidades_selecionadas.append("(X) PREMIAÇÃO")
            self.outras_modalidades_entry.delete(0, 'end')
            self.outras_modalidades_entry.insert(0, ' '.join(modalidades_selecionadas))


        # Criar as variáveis de controle para os botões de seleção
        mobilidade_var = tk.BooleanVar()
        saude_var = tk.BooleanVar()
        educacao_var = tk.BooleanVar()
        cultura_var = tk.BooleanVar()
        premiacao_var = tk.BooleanVar()
        select_all_var_two = tk.BooleanVar()

        # Criar o rótulo
        ttk.Label(self.entry_frame_inside_canvas, text="Outras modalidades:").pack(fill="x", padx=(140, 0), pady=(5))

        # Criar os botões de seleção
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Mobilidade", variable=mobilidade_var, command=atualizar_outras_modalidades).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Saúde", variable=saude_var, command=atualizar_outras_modalidades).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Educação", variable=educacao_var, command=atualizar_outras_modalidades).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Cultura", variable=cultura_var, command=atualizar_outras_modalidades).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Premiação", variable=premiacao_var, command=atualizar_outras_modalidades).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Selecionar todas", variable=select_all_var_two, command=atualizar_outras_modalidades).pack(fill="x", padx=(140, 0), pady=(5))

        # Campo de entrada para mostrar as modalidades selecionadas
        self.outras_modalidades_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.outras_modalidades_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        # Função para atualizar o campo de entrada com as opções selecionadas
        def atualizar_layout_cartao():
            layout_selecionados = []
            if select_all_var_three.get():
                yucard_multi_var.set(True)
                yucard_black_var.set(True)
                layout_selecionados.extend(["(X) YUCARD MULTI", "(X) YUCARD BLACK"])
            else:
                if yucard_multi_var.get():
                    layout_selecionados.append("(X) YUCARD MULTI")
                if yucard_black_var.get():
                    layout_selecionados.append("(X) YUCARD BLACK")
            self.layout_cartao_entry.delete(0, 'end')  # Limpar o campo de entrada
            self.layout_cartao_entry.insert(0, ' '.join(layout_selecionados))

        # Criar as variáveis de controle para os botões de seleção
        yucard_multi_var = tk.BooleanVar()
        yucard_black_var = tk.BooleanVar()
        select_all_var_three = tk.BooleanVar()

        # Criar o rótulo
        ttk.Label(self.entry_frame_inside_canvas, text="Layout do cartão:").pack(fill="x", padx=(140, 0), pady=(5))

        # Criar os botões de seleção
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="YUCARD MULTI", variable=yucard_multi_var, command=atualizar_layout_cartao).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="YUCARD BLACK", variable=yucard_black_var, command=atualizar_layout_cartao).pack(fill="x", padx=(140, 0), pady=(5))
        ttk.Checkbutton(self.entry_frame_inside_canvas, text="Selecionar Todos", variable=select_all_var_three, command=atualizar_layout_cartao).pack(fill="x", padx=(140, 0), pady=(5))

        # Campo de entrada para mostrar as opções selecionadas
        self.layout_cartao_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.layout_cartao_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

    

        # Texto padrão para o prazo do contrato
        TAXA_ADM_PADRAO = "0,00 % (ZERO POR CENTO)"
        TAXA_ZERO_REAIS = "R$ 0,00 (ZERO REAIS)"
 
        ttk.Label(self.entry_frame_inside_canvas, text="Taxa Administração sobre consumo:").pack(fill="x", padx=(80, 0), pady=(5))
        self.tx_adm_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.tx_adm_entry.insert(0, TAXA_ADM_PADRAO)
        self.tx_adm_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Taxa Implantação do sistema:").pack(fill="x", padx=(80, 0), pady=(5))
        self.tx_Imp_sistema_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.tx_Imp_sistema_entry.insert(0, TAXA_ZERO_REAIS)
        self.tx_Imp_sistema_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Taxa Emissão 1°via do cartão:").pack(fill="x", padx=(80, 0), pady=(5))
        self.tx_emissao_pvia_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.tx_emissao_pvia_entry.insert(0, TAXA_ZERO_REAIS)
        self.tx_emissao_pvia_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="Taxa Emissão 2°via do cartão:").pack(fill="x", padx=(80, 0), pady=(5))
        self.tx_emissao_svia_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.tx_emissao_svia_entry.insert(0, TAXA_ZERO_REAIS)
        self.tx_emissao_svia_entry.pack(fill="x", ipady = 2, padx=(80, 0), pady=(0))

        ttk.Label(self.entry_frame_inside_canvas, text="taxa por cartão/mês:").pack(fill="x", padx=(80, 0), pady=(5))
        self.tx_por_cartao_entry = ttk.Entry(self.entry_frame_inside_canvas)
        self.tx_por_cartao_entry.insert(0, TAXA_ZERO_REAIS)
        self.tx_por_cartao_entry.pack(fill="x", padx=(80, 0), pady=(0, 50))

    def consultar_cnpj(self):

        # Limpar os campos antes de preenchê-los com novos dados
        self.limpar_campos()

        cnpj = self.cnpj_emp_entry.get()
        if not cnpj:
            self.falar_mensagem("Por favor, insira um CNPJ válido!")
            messagebox.showerror("Erro", "Por favor, insira um CNPJ válido!")
            return

        # Consultar o CNPJ
        dados_empresa = consulta_cnpj(cnpj)

        # Verificar se os dados foram encontrados
        if not dados_empresa:
            self.falar_mensagem("CNPJ não encontrado!")
            messagebox.showerror("Erro", "CNPJ não encontrado!")
            return

        # Preencher os campos com as informações retornadas
        self.razao_social_entry.insert(0, dados_empresa['nome'])
        # Preencher outros campos...
        self.endereco_fiscal_entry.insert(0, dados_empresa['logradouro'])
        self.num_local_entry.insert(0, dados_empresa['numero'])
        self.bairro_emp_entry.insert(0, dados_empresa['bairro'])
        self.complemento_emp_entry.insert(0, dados_empresa['complemento'])
        self.cep_emp_entry.insert(0, dados_empresa['cep'])
        self.nome_fantasia_entry.insert(0, dados_empresa['fantasia'])
        self.contato_financeiro_entry.insert(0, f"{dados_empresa['telefone']} / {dados_empresa['email']}")

        print(dados_empresa.get('qsa', []))

        representante_legal = dados_empresa.get('qsa', [{}])[0].get('nome', '')
        self.representante_legal_entry.insert(0, str(representante_legal))
        
        self.falar_mensagem("CNPJ consultado com sucesso!")
        # mensagem = ("Consulta CNPJ", "CNPJ consultado com sucesso!")
        # messagebox.showinfo(*mensagem)
        messagebox.showinfo("Consulta CNPJ", "CNPJ consultado com sucesso!")

    def limpar_campos(self):
        # Limpar todos os campos de entrada
        self.razao_social_entry.delete(0, tk.END)
        self.endereco_fiscal_entry.delete(0, tk.END)
        self.num_local_entry.delete(0, tk.END)
        self.bairro_emp_entry.delete(0, tk.END)
        self.complemento_emp_entry.delete(0, tk.END)
        self.cep_emp_entry.delete(0, tk.END)
        self.nome_fantasia_entry.delete(0, tk.END)
        self.contato_financeiro_entry.delete(0, tk.END)
        self.representante_legal_entry.delete(0, tk.END)

    def criar_contrato(self, pasta_cliente):
        # Verificar se todos os campos foram preenchidos
        if not self.razao_social_entry.get():
            self.falar_mensagem("Por favor, preencha todos os campos!")
            messagebox.showerror("Erro", "Por favor, preencha todos os campos!")
            return

        # Coletar os dados dos campos adicionais
        data = {
            "cnpj_emp": self.cnpj_emp_entry.get(),
            "razao_social": self.razao_social_entry.get(),
            "endereço_fiscal": self.endereco_fiscal_entry.get(),
            "num_local": self.num_local_entry.get(),
            "bairro_emp": self.bairro_emp_entry.get(),
            "complemento_emp": self.complemento_emp_entry.get(),
            "cep_emp": self.cep_emp_entry.get(),
            "nome_fantasia": self.nome_fantasia_entry.get(),
            "contato_financeiro": self.contato_financeiro_entry.get(),
            "representante_legal": self.representante_legal_entry.get(),
            "cpf_rep": self.cpf_rep_entry.get(),
            "num_documento": self.num_documento_entry.get(),
            "cod_emissor_rep": self.cod_emissor_rep_entry.get(),
            "contato_fon_whats_rep": self.contato_fon_whats_rep_entry.get(),
            "contato_email_rep": self.contato_email_rep_entry.get(),
            "setor_resp": self.setor_resp_entry.get(),
            "cpf_resp": self.cpf_resp_entry.get(),
            "doc_resp": self.doc_resp_entry.get(),
            "cod_emissor_resp": self.cod_emissor_resp_entry.get(),
            "contato_fon_whats_resp": self.contato_fon_whats_resp_entry.get(),
            "contato_email_resp": self.contato_email_resp_entry.get(),
            "modalidade_pgto": self.modalidade_pgto_combobox.get(),
            "prazo_contrato": self.prazo_contrato_entry.get(),
            "vlr_mensal": self.vlr_mensal_entry.get(),
            "vlr_anual": self.vlr_anual_entry.get(),
            "modalidade_pat": self.modalidade_pat_entry.get(),
            "outras_modalidades": self.outras_modalidades_entry.get(),
            "layout_cartao": self.layout_cartao_entry.get(),
            "tx_adm": self.tx_adm_entry.get(),
            "tx_Imp_sistema": self.tx_Imp_sistema_entry.get(),
            "tx_emissao_pvia": self.tx_emissao_pvia_entry.get(),
            "tx_emissao_svia": self.tx_emissao_svia_entry.get(),
            "tx_por_cartao": self.tx_por_cartao_entry.get()
        }

        razao_social = self.razao_social_entry.get()

        # Criar o documento Word
        nome_documento = f"contrato_{razao_social}"
        self.criar_documento_word(data, nome_documento)

        # Exibir a mensagem de confirmação e opção de impressão
        self.show_confirmation_message(nome_documento)

        # Criar o contrato usando os dados coletados
        self.falar_mensagem("Contrato criado com sucesso, deseja imprimi-lo?")
        messagebox.showinfo("Contrato", "Contrato criado com sucesso!")


    def criar_documento_word(self, data, doc_name):
        # Carregar o modelo do documento Word
        document = Document("yucard_contrato_modelo.docx")

        for table in document.tables: 
            for rows in table.rows:
                for cells in rows.cells:
                    for paragraph in cells.paragraphs:
                        for key in data.keys():
                            if key in paragraph.text:
                                run = paragraph.runs
                                for i in range(len(run)):
                                    if key in run[i].text:
                                        run[i].text = run[i].text.replace(key , data[key])

        # Verifica se a pasta do cliente já existe, se não, cria
        razao_social = self.razao_social_entry.get()
        pasta_cliente = os.path.join(os.getcwd(), razao_social)
        if not os.path.exists(pasta_cliente):
            os.makedirs(pasta_cliente)
        
        # Define o caminho completo para o arquivo .docx
        caminho_arquivo_docx = os.path.join(pasta_cliente, doc_name + ".docx")

        # Salvar o documento na pasta do cliente
        document.save(caminho_arquivo_docx)

        # Retorna o caminho completo para o arquivo .docx
        return caminho_arquivo_docx
    

    def show_confirmation_message(self, nome_documento):
        # Função para exibir a confirmação de impressão

        message = f"O contrato foi gerado com sucesso para '{nome_documento}'!\nDeseja imprimir o documento?"

        # Label para exibir a mensagem
        ttk.Label(self.root, text=message).pack(pady=10)

        width_window = 700
        heigth_window = 500

        width_screen = root.winfo_screenwidth()
        heigth_screen = root.winfo_screenheight()

        xposition = (width_screen - width_window) // 2
        yposition = (heigth_screen - heigth_window) // 2

        self.root.geometry(f"{width_window}x{heigth_window}+{xposition}+{yposition}")


        # Botão "Sim" para imprimir o documento
        ttk.Button(self.root, text="Sim", command=lambda: self.imprimir_contrato(nome_documento)).pack()

        # Botão "Não" para cancelar a impressão
        ttk.Button(self.root, text="Não", command=self.root.destroy).pack(pady=(0, 20))

    def imprimir_contrato(self, nome_documento):

        razao_social = self.razao_social_entry.get()
        pasta_cliente = os.path.join(os.getcwd(), razao_social)
        
        # Caminho completo para o documento
        caminho_documento = os.path.join(pasta_cliente, nome_documento + ".docx")
        
        # Verificar se o arquivo existe
        if not os.path.exists(caminho_documento):
            print(f"Erro: O arquivo '{nome_documento}.docx' não existe no diretório do script.")
            return
        
        # Encontrar a impressora padrão
        printer_name = win32print.GetDefaultPrinter()

        # Imprimir o documento na impressora padrão
        win32api.ShellExecute(0, "print", caminho_documento, f'/d:"{printer_name}"', ".", 0)
        
        # Fechar a janela após a ação
        self.root.destroy()

    


if __name__ == "__main__":

    root = tk.Tk()

    root.configure(bg="#3763AF")

    app = AplicativoContrato(root)
    root.mainloop()