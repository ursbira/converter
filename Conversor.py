import os
import sys
import tkinter as tk
from tkinter import messagebox, filedialog
from tkinter import PhotoImage
import converter
from datetime import datetime
from package import get_date_time
from package import funcger
from package.funcger import obter_cod_emp


def create_window():
    # Cria a janela principal
    window = tk.Tk()
    window.title("Conversor Linkie")
    largura = 600
    altura = 600
    window.geometry(f'{largura}x{altura}')

    # Maneira nova de verificar se as imagens existem depois que
    # passei a compilar incluindo no pyinstaller:
    # ? --add-data "favicon.ico;."
    # ? --add-data "logo_linkie_1.png;."
    # ? --add-data "logo_version.png;."

    if getattr(sys, 'frozen', False):
        # Se estiver executando a partir do executável congelado
        base_path = sys._MEIPASS
    else:
        # Se estiver executando a partir do código fonte
        base_path = os.path.abspath(".")

    my_icon = os.path.join(base_path, 'favicon.ico')
    image_top_left = os.path.join(base_path, 'logo_linkie_1.png')
    image_bottom_right = os.path.join(base_path, 'logo_version.png')
    # Configurar o ícone da janela
    window.iconbitmap(my_icon)
    # Adicionar a imagem no canto superior esquerdo
    image_top = PhotoImage(file=image_top_left)
    label_top_left = tk.Label(window, image=image_top)
    label_top_left.place(x=10, y=40)
    # Adicionar a imagem no canto inferior direito
    image_bottom = PhotoImage(file=image_bottom_right)
    label_bottom_right = tk.Label(window, image=image_bottom)
    label_bottom_right.place(x=(largura * (1-0.10)), y=(altura * (1-0.38)))

    imagens_existem_antiga = False
    if imagens_existem_antiga:
        # Caminhos para as imagens e ícone (modifique conforme necessário)
        my_icon = 'favicon.ico'
        image_top_left = 'logo_linkie_1.png'
        image_bottom_right = 'logo_version.png'

        if os.path.isfile(my_icon):
            window.iconbitmap(my_icon)

        # Adicionar a imagem no canto superior esquerdo
        if os.path.isfile(image_top_left):
            image_top = PhotoImage(file=image_top_left)
            label_top_left = tk.Label(window, image=image_top)
            label_top_left.place(x=10, y=40)

        # Adicionar a imagem no canto inferior direito
        if os.path.isfile(image_bottom_right):
            image_bottom = PhotoImage(file=image_bottom_right)
            label_bottom_right = tk.Label(window, image=image_bottom)
            label_bottom_right.place(x=(largura * (1-0.10)), y=(altura * (1-0.38)))

    data_hoje = get_date_time()

    # Parâmetros de cores
    cor_fundo = '#f4fff0'
    cor_fg = '#ae4fff'
    cor_fg1 = '#fe4fff' 
    cor_1 = 'lightyellow'
    cor_2 = 'white'
    cor_3 = '#0f0f0f'
    cor_aviso = '#0f0f0f'
    cor_alerta = 'brown'
    cor_erro = 'red'
    # Configurar cor de fundo
    window.configure(bg=cor_fundo)

    # Controlar se a janela pode ser redimensionada
    window.resizable(width=False, height=False)

    # Mensagens, Avisos e Alertas
    # mens_1 = "DRG 2.1"
    mens_1: str = 'Versão para uso do Backoffice da Linkie'
    mens_2: str = 'Link Inteligência Empresarial'
    mens_3: str = f'{"*" * (largura//20)} DRG 2.1 {"*" * (largura//20)}'
    mens_4: str = f'|Licença de uso para clientes Linkie. {data_hoje[1]} |'
    mens_5: str = 'Testado Backoffice Linkie 01/01/2025'
    # Variável para armazenar o caminho do arquivo selecionado
    selected_file = tk.StringVar()

    def fechar_programa(event=None):
        window.destroy()

    # Função para abrir o seletor de arquivos
    def select_file():
        file_path = filedialog.askopenfilename(
            filetypes=[("Arquivos Excel", "*.xls;*.xlsx"),
                       ("Arquivos CSV", "*.csv")
                       ])
        if file_path:
            selected_file.set(file_path)
            # messagebox.showinfo("Arquivo Selecionado", f"Arquivo selecionado:\n{file_path}")

    label = tk.Label(window,
                     text="Conversor de arquivos para DRG 2.1.",
                     bg=cor_fundo,
                     fg='blue')
    label.pack(pady=10)

    # Botão para selecionar o arquivo
    select_file_button = tk.Button(window, text="Selecionar Arquivo", bg=cor_1, fg=cor_fg,
                                   command=select_file)
    select_file_button.pack(pady=10)

    # Rótulo para exibir o arquivo selecionado
    file_label = tk.Label(window, textvariable=selected_file,
                          wraplength=largura, justify="left", bg=cor_fundo, fg=cor_fg1)
    file_label.pack(pady=5)

    # Entrada para o ano
    year_frame = tk.Frame(window, bg=cor_fundo)
    year_frame.pack(pady=5)

    year_label = tk.Label(year_frame, text="Informe o ano:", bg=cor_fundo, fg=cor_fg)
    year_label.grid(row=0, column=0, padx=5)

    year_entry = tk.Entry(year_frame, bg=cor_1)
    year_entry.grid(row=0, column=1, padx=5)
    ano_atual = datetime.now().year
    year_entry.insert(0, str(ano_atual))
    year_entry.focus_set()
    # Spinbox para selecionar o mês
    month_frame = tk.Frame(window, bg=cor_fundo)
    month_frame.pack(pady=5)

    month_label = tk.Label(month_frame, text="Selecione o mês:", bg=cor_fundo, fg=cor_fg)
    month_label.grid(row=0, column=0, padx=5)
    month_spinbox = tk.Spinbox(month_frame, from_=1, to=12, bg=cor_1, fg=cor_fg)
    month_spinbox.grid(row=0, column=1, padx=5)

    # Radiobuttons para Balancete ou Relatório
    report_frame = tk.Frame(window, bg=cor_fundo)
    report_frame.pack(pady=5)

    report_type_label = tk.Label(report_frame, text="Selecione o tipo:", bg=cor_fundo, fg=cor_fg)
    report_type_label.grid(row=0, column=0, padx=5)
    report_type = tk.StringVar()
    report_type.set("Balancete")
    balancete_rb = tk.Radiobutton(report_frame, text="Balancete",
                                  variable=report_type, value="Balancete", bg=cor_fundo, fg=cor_fg)
    balancete_rb.grid(row=0, column=1, padx=5)
    relatorio_rb = tk.Radiobutton(report_frame, text="Relatório",
                                  variable=report_type, value="Relatório", bg=cor_fundo, fg=cor_fg)
    relatorio_rb.grid(row=1, column=1, padx=5)

    # Frame para os controles
    ext_frame = tk.Frame(window, bg=cor_fundo)
    ext_frame.pack(padx=10, pady=10)

    # Label explicativa
    report_type_label = tk.Label(ext_frame, text="Mês por extenso?", bg=cor_fundo, fg=cor_fg)
    report_type_label.grid(row=0, column=0, padx=5)

    # Variável para armazenar o estado do Checkbutton
    is_selected = tk.BooleanVar(value=False)

    # Checkbutton para a opção
    unique_option_cb = tk.Checkbutton(
        ext_frame,
        text="(para DRG antigo)",
        variable=is_selected,
        onvalue=True,
        offvalue=False,
        bg=cor_fundo,
        fg=cor_fg
    )
    unique_option_cb.grid(row=0, column=1, padx=5)

    # OptionMenu para selecionar a empresa
    company_frame = tk.Frame(window, bg=cor_fundo)
    company_frame.pack(pady=5)
    company_label = tk.Label(company_frame, text="Selecione a empresa:",
                             bg=cor_fundo, fg=cor_fg)
    company_label.grid(row=0, column=0, padx=5)

    client_version = False
    if client_version:
        # * Alterado para compilar para as Audi da Autobel dia 28/11/25
        # ! Para a Autobel tem que alterar linha 106 filetypes para CSV
        companies = ['Amauto Mitsubishi', 'Dubai Nissan',
                     'Grand Cite Renault', 'Amauto Kia']
        # companies = ['Autobel', 'Audi Campo Grande', 'Audi Cuiabá', 'AF Autobel']
        # companies = ['Leva Ipatinga', 'Leva Itabira']
        # companies = ['Renovel']
        # companies = ['Tropical Fiat', 'Tropical Multimarcas',
        #              'Marlin Multimarcas', 'Marlin Nissan', 'Marlin Renault']
        # companies = ['Niscar', 'Niscar Select', 'Niscar Patos']

    else:
        companies = ['Contorno',
                     'Niscar', 'Niscar Select', 'Niscar Patos',
                     'Nettai', 'BPCar', 'Autobel', 'AF Autobel',
                     'Audi Campo Grande', 'Audi Cuiabá',
                     'Renovel', 'Autojin', 'Guima', 'Guima Bajai',
                     'Rodaleve VC', 'Rodaleve Jequié',
                     'Amauto Mitsubishi', 'Dubai Nissan',
                     'Grand Cite Renault', 'Amauto Kia',
                     'Marlin Multimarcas', 'Marlin Nissan', 'Marlin Renault',
                     'Tropical Fiat', 'Tropical Multimarcas',
                     'Da Fonte', 'Ippon VC', 'Ippon Itabuna',
                     'Leva Ipatinga', 'Leva Itabira',
                     'Cycosa HMB', 'Cycosa Imports',
                     'Cycosa GWM Maceió', 'Cycosa GWM Aracaju',
                     'Sevel Aracaju', 'Serigy',
                     'Retirauto', 'Avanta', 'Paraguassu Feira (V84)',
                     'Paraguassu Feira SR (V81)', 'Paraguassu Serrinha (V72)',
                     'Paraguassu Alagoinhas (V86)', 'Paraguassu SAJ (V95)',
                     'Gallotti REC', 'Gallotti SSA', 'Gallotti FSA',
                     'Gallotti VTC', 'Gallotti JUA', 'Gallotti SCA',
                     'Gallotti LEM',
                     ]

    selected_company = tk.StringVar()
    selected_company.set(companies[0])
    company_menu = tk.OptionMenu(company_frame, selected_company, *companies)
    company_menu.grid(row=0, column=1, padx=10)

    # Função para validar a entrada do ano
    def validate_year(year):
        try:
            year_int = int(year)
            if 2021 <= year_int <= 2035:
                return True
            else:
                # messagebox.showerror("Erro", "Ano fora do intervalo permitido (2021-2035).")
                mens_1 = 'Ano fora do intervalo permitido (2021-2035).'
                b_status_1.config(fg=cor_erro, bg="yellow", font=("Arial", 16),
                                  text=mens_1)
                return False
        except ValueError:
            # messagebox.showerror("Erro", "Ano inválido. Por favor, insira um número.")
            mens_1 = 'Ano inválido. Favor, insirir um número.'
            b_status_1.config(fg=cor_erro, bg=cor_fundo, font=("Arial", 12),
                              text=mens_1)
            return False

    # Função para capturar os valores e imprimir no console
    def submit():
        if not selected_file.get():
            mens_1 = 'Erro: Por favor, selecione um arquivo.'
            b_status_1.config(fg=cor_erro, bg=cor_fundo, font=("Arial", 12),
                              text=mens_1)
            return

        # Definir se os nomes dos meses ficarão por extenso
        if is_selected.get():
            unique_option_cb.config(text="Mês por extenso!")
            m_extenso = True
        else:
            m_extenso = False
            unique_option_cb.config(text="Mês em numeral")

        # Pega o nome da empresa Selecionada
        company = selected_company.get()
        # Obter o dicionário com os dados das empresas
        dict_emp = funcger.dictionary_emp()
        cod_emp = obter_cod_emp(dict_emp, company)

        year = year_entry.get()
        if not validate_year(year):
            return

        month = month_spinbox.get()
        report = report_type.get()
        if report == 'Balancete':
            n_report: int = 1
        else:
            n_report: int = 2
        # company = selected_company.get()
        file_in = selected_file.get()
        via_tela = 1
        confirm = converter.main(via_tela, file_in, int(year),
                                 int(month), cod_emp, n_report, m_extenso)
        b_status_1.config(fg=cor_aviso, bg=cor_fundo, font=("Arial", 12),
                          text=confirm[2])
        b_status_2.config(fg=cor_aviso, bg=cor_fundo, font=("Arial", 12),
                          text=confirm[3])
        b_status_3.config(fg=cor_aviso, bg=cor_fundo, font=("Arial", 12),
                          text=confirm[4])
        b_status_4.config(fg=cor_aviso, bg=cor_fundo, font=("Arial", 12),
                          text=confirm[5])
        b_status_5.config(fg=cor_aviso, bg=cor_fundo, font=("Arial", 12),
                          text=confirm[6])

    # Botão para Converter os dados
    submit_button = tk.Button(window, text="Converter",
                              command=submit, bg=cor_3, fg=cor_fg)
    submit_button.pack(padx=10)

    # Barra de Status
    line_top = tk.Canvas(window, height=5, bg=cor_2, highlightthickness=0)
    line_top.create_line(0, 2, largura, 2, dash=(1, 1), fill="red")
    line_top.pack(fill="x", pady=5)

    status_frame = tk.Frame(window, relief="solid", bd=2, bg=cor_fundo)
    status_frame.pack(pady=5)

    b_status_1 = tk.Label(status_frame, text=mens_1, bg=cor_fundo,
                          fg='purple')
    b_status_1.grid(row=0, column=0, padx=10)
    b_status_2 = tk.Label(status_frame, text=mens_2, bg=cor_fundo,
                          fg='purple')
    b_status_2.grid(row=1, column=0, padx=10)
    b_status_3 = tk.Label(status_frame, text=mens_3, bg=cor_fundo,
                          fg='purple')
    b_status_3.grid(row=2, column=0, padx=10)
    b_status_4 = tk.Label(status_frame, text=mens_4, bg=cor_fundo,
                          fg='purple')
    b_status_4.grid(row=3, column=0, padx=10)
    b_status_5 = tk.Label(status_frame, text=mens_5, bg=cor_fundo,
                          fg='purple')
    b_status_5.grid(row=4, column=0, padx=10)

    # Vinculando a tecla Esc para fechar o programa
    window.bind("<Escape>", fechar_programa)

    # Inicia o loop principal da interface gráfica
    window.mainloop()


if __name__ == "__main__":
    create_window()
