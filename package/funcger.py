import os
import pandas as pd
from pandas import DataFrame
from typing import Tuple
from typing import Dict
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.worksheet.table import Table, TableStyleInfo
from datetime import datetime
import uuid
from .conv_dealer_win import bal_dealer_windows
from .conv_nbs import bal_nbs
from .conv_dealer_work import bal_dealer_workflow
from .conv_bravos_apollo import bal_bravos_apollo

# Alterado para compilar para a Autobel dia 28/10/25


def format_guia_balancete(df: DataFrame, arquivo_out: str) -> None:
    cor_head = 'FFFF00'
    workbook = load_workbook(arquivo_out)
    worksheet = workbook['balancetes']
    # Definir larguras para as colunas
    worksheet.column_dimensions['A'].width = 6
    worksheet.column_dimensions['B'].width = 6
    worksheet.column_dimensions['C'].width = 7
    worksheet.column_dimensions['D'].width = 15
    worksheet.column_dimensions['E'].width = 10
    worksheet.column_dimensions['F'].width = 28
    worksheet.column_dimensions['G'].width = 20
    worksheet.column_dimensions['H'].width = 45
    worksheet.column_dimensions['I'].width = 16
    worksheet.column_dimensions['J'].width = 7

    # Aplicar formatação de número na coluna I, coluna 9, (Movimento)
    for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row,
                                   min_col=9, max_col=9):
        for cell in row:
            cell.number_format = '#,##0.00'

    # Congelar painéis na célula B2
    worksheet.freeze_panes = 'B2'

    # Aplicar centralização
    columns_to_center = ['A', 'B', 'C', 'D', 'F', 'J']
    for col in columns_to_center:
        for cell in worksheet[col]:
            cell.alignment = Alignment(horizontal='center')

    # Aplicar fonte Arial tamanho 12 para todas as células
    arial_font = Font(name='Arial', size=12)
    for row in worksheet.iter_rows():
        for cell in row:
            cell.font = arial_font

    # Aplicar cor no cabeçalho
    header_fill = PatternFill(start_color=cor_head, end_color=cor_head,
                              fill_type="solid")
    header_font = Font(name='Arial', size=12, bold=True)
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font

    # Criar uma tabela na aba "Balancete"
    tab = Table(displayName="TabelaBalancete", ref=f"A1:J{len(df) + 1}")

    # Aplicar estilo à tabela
    style = TableStyleInfo(
        name="TableStyleMedium14",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    tab.tableStyleInfo = style
    worksheet.add_table(tab)

    # Salvar as alterações no arquivo
    workbook.save(arquivo_out)


def criar_resumo(df: DataFrame, arquivo_out: str) -> None:
    # Gravar o Resumo
    resumo_df = df.groupby('centro_custo_bal', as_index=False)['movimento'].sum()
    with pd.ExcelWriter(arquivo_out, mode='a', engine='openpyxl') as writer:
        resumo_df.to_excel(writer, sheet_name='Resumo', index=False)

    # Ajustar a largura das colunas
    workbook = load_workbook(arquivo_out)
    worksheet = workbook['Resumo']

    # Definir larguras para as colunas
    worksheet.column_dimensions['A'].width = 22
    worksheet.column_dimensions['B'].width = 12

    # Adicionar a linha de totalização no final
    last_row = worksheet.max_row + 1
    worksheet[f"A{last_row}"] = "Resultado"
    worksheet[f"B{last_row}"] = f"=SUM(B2:B{last_row - 1})"

    # Aplicar formatação de número na coluna B (Movimento)
    for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row,
                                   min_col=2, max_col=2):
        for cell in row:
            cell.number_format = '#,##0.00'

    # Salvar as alterações no arquivo
    workbook.save(arquivo_out)


def mes_ext(col_mes: str, df: DataFrame) -> DataFrame:
    meses_nome = {1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL",
                  5: "MAIO", 6: "JUNHO", 7: "JULHO", 8: "AGOSTO",
                  9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO",
                  12: "DEZEMBRO"}
    df[col_mes] = df[col_mes].map(meses_nome)

    return df


def get_date_time() -> list:

    data_today = datetime.now()
    data_only = data_today.strftime('%d/%m/%Y')
    data_hora = data_today.strftime('%d/%m/%Y %H:%M:%S')

    return [data_today, data_only, data_hora]


def get_report(id) -> Tuple:
    # Definir o que vai ser convertido
    report = 'Não definido'
    achou = False
    conversion_target = {0: 'Não Converter',
                         1: 'Balancete',
                         2: 'Razão Dealernet',
                         3: 'Razão NBS',
                         99: 'Genérico'}
    if id in conversion_target:
        report = conversion_target[id]
        achou = True

    return (achou, report)


def bal_aviso(arquivo_in: str,
              arquivo_out: str,
              current_month: int,
              current_year: int,
              number_of_char: int,
              data_origin: str,
              character_of_depart: str,
              conversion_target: int,
              cod_emp: int) -> None:
    # Mantida a mesma assinatura para ficar compatível com as funções
    # que realmente convertem o balancete.
    # todo Criei as mensagens mas não coloquei para mostrar
    # todo não testei ainda se chegar a chamar essa função
    mens_2: str = '[Alerta]: Sistema de Automação Comercial Não definido ou Outros.'
    mens_3: str = '[Alerta]: Não existem definições de conversão.'
    mens_4: str = '[Alerta]: Verifique o cadastro do cliente com a Linkie.'
    mens_5: str = f'[Alerta]: Cod. Emp: {cod_emp} para converter: {conversion_target}'


def get_sac(id_sac: int) -> Tuple:
    achou = False
    n_sac = 'Não definido'

    list_sac = {0: 'Não definido',
                1: 'Dealernet Windows',
                2: 'Dealernet Workflow',  # conta com 16 caracteres
                3: 'NBS',                 # conta com 15 caracteres
                4: 'Bravos/Apollo',
                5: 'Dealernet Workflow',  # conta com 15 caracteres
                6: 'NBS',                 # conta com 12 caracteres
                7: 'NBS',                 # conta com 13 caracteres
                8: 'NBS',                 # conta com 17 caracteres
                9: 'NBS',                 # conta com 16 caracteres Contorno
                99: 'Outros'}

    if id_sac in list_sac:
        achou = True
        n_sac = list_sac[id_sac]

    return (achou, n_sac)


def record_properties(arquivo_out: str, title=None, subject=None,
                      description=None, keywords=None, category=None) -> None:

    # Carrega o arquivo Excel com openpyxl
    wb = load_workbook(arquivo_out)

    # Definir os valores padrões
    default_values = {
            'title': 'Balancete leiaute Padrão urs.bira',
            'subject': 'Balancete mensal',
            'description': 'Balancete por Centro de Resultado',
            'keywords': 'balancete, padrão, centro, resultado',
            'category': 'Confidencial'
        }
    # Atribui os valores dos parâmetros, usando os valores padrão se necessário
    title = title if title is not None else default_values['title']
    subject = subject if subject is not None else default_values['subject']
    description = description if description is not None else default_values['description']
    keywords = keywords if keywords is not None else default_values['keywords']
    category = category if category is not None else default_values['category']

    # Define as propriedades do documento
    props = wb.properties
    props.title = title
    props.author = "Ubiratan Rocha da Silva"
    props.subject = subject
    props.creator = "Ubiratan Rocha da Silva"
    props.description = description
    props.keywords = keywords
    props.category = category
    props.mailbox = 'urs.bira@gmail.com'

    # Adiciona uma propriedade personalizada
    # custom_props = {'Mailbox': 'urs.bira@gmail.com',
    #                 'Phone Number': '71 99295 6460',
    #                 'Manager': 'Ubiratan Rocha da Silva',
    #                 'Company': 'Linkie'}

    # Adiciona propriedades personalizadas ao workbook
    # wb.properties.custom = custom_props

    # Salva arquivo com as propriedades atualizadas
    wb.save(arquivo_out)


def check_if_file_exists(arquivo_in: str) -> Tuple:
    '''
    Verifica se o arquivo de entrada existe.

    Recebe uma string com o nome do arquivo.E True ou False se vai mostra
    os dados do arquivo
    Verifica se o arquivo existe e se é um arquivo.
    Coleta o nome, a extensão, o tamanho, data de criação e de modificação

    Parâmetros:
    arquivo_in (str): String com o nome do arquivo

    Retorna:
    Retorna uma Tupla com os dados do arquivo se existir.
    '''
    if os.path.exists(arquivo_in) and os.path.isfile(arquivo_in):
        nome_arquivo = os.path.basename(arquivo_in)
        nome, extensao = os.path.splitext(nome_arquivo)
        tamanho = os.path.getsize(arquivo_in)
        data_criacao = datetime.fromtimestamp(
            os.path.getctime(arquivo_in)).strftime('%d/%m/%Y %H:%M:%S')
        data_modificacao = datetime.fromtimestamp(
            os.path.getmtime(arquivo_in)).strftime('%d/%m/%Y %H:%M:%S')
        file_d = (True, nome, extensao, tamanho,
                  data_criacao, data_modificacao)
        return file_d
    else:
        return (False, None, None, None, None, None)


def executar_instrucoes(id_sac: int, name_sac: str, id_emp: int,
                        trial_balance_file: str, arq_out: str,
                        conversion_target: int, current_month: int,
                        current_year: int, data_origin: str,
                        m_extenso: bool) -> Tuple:

    character_of_depart: str = 'Não definido'
    number_of_char: int = 0
    mens_2 = ''

    # Associar as funções aos nomes dos Sistema de Automação Comercial
    # Os nomes das chaves devem ser iguais aos da função get_sac em funcger.py
    funcoes = {'Dealernet Windows': bal_dealer_windows,
               'NBS': bal_nbs,
               'Dealernet Workflow': bal_dealer_workflow,
               'Bravos/Apollo': bal_bravos_apollo,
               'Não definido': bal_aviso,
               'Outros': bal_aviso}

    # Executar outras atividades específicas para cada Sistema
    # Ao incluir um valor aqui definir também no dicionário list_sac
    match id_sac:
        case 1:
            # (Dealernet Windows)
            number_of_char: int = 16
        case 2:
            # (Dealernet Workflow)
            number_of_char: int = 16
            character_of_depart: str = 'C.R.'
        case 3:
            # (NBS)
            number_of_char: int = 15
        case 4:
            # (Bravos/Apollo)
            nada = 0
            # Em autobel.py tem opção para gerar mais de um mês.
            # então na hora de converter tem que ter na pasta somente
            # os arquivos que se deseja converter.
            # E os arquivos são com extensão .csv
        case 5:
            # (Dealernet Workflow)
            number_of_char: int = 15
            character_of_depart: str = 'C.R.'
        case 6:
            # (NBS)
            number_of_char: int = 12
        case 7:
            # (NBS)
            number_of_char: int = 13
        case 8:
            # (NBS)
            number_of_char: int = 17
        case 9:
            # (NBS) Contorno
            number_of_char: int = 16

        case _:
            mens_2 = f'Valor desconhecido: id_emp: {id_emp}'

    # Executa a função específica do cliente se identificado
    check_conversion = funcoes[name_sac](trial_balance_file, arq_out,
                                         current_month, current_year,
                                         number_of_char, data_origin,
                                         character_of_depart,
                                         conversion_target,
                                         id_emp, m_extenso)

    return (check_conversion[0], check_conversion[1], mens_2)


def dictionary_emp() -> Dict:
    d_e = {
        53: {'Grupo': 'Gallotti', 'n_emp': 'Gallotti REC',
             'bandeira': 'Iveco', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        54: {'Grupo': 'Gallotti', 'n_emp': 'Gallotti SSA',
             'bandeira': 'Iveco', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        55: {'Grupo': 'Gallotti', 'n_emp': 'Gallotti FSA',
             'bandeira': 'Iveco', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        56: {'Grupo': 'Gallotti', 'n_emp': 'Gallotti VTC',
             'bandeira': 'Iveco', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        57: {'Grupo': 'Gallotti', 'n_emp': 'Gallotti JUA',
             'bandeira': 'Iveco', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        58: {'Grupo': 'Gallotti', 'n_emp': 'Gallotti SCA',
             'bandeira': 'Iveco', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        59: {'Grupo': 'Gallotti', 'n_emp': 'Gallotti LEM',
             'bandeira': 'Iveco', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        60: {'Grupo': 'Niscar', 'n_emp': 'Niscar',
             'bandeira': 'Nissan', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        61: {'Grupo': 'Rollemberg', 'n_emp': 'Renovel',
             'bandeira': 'Renault', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        62: {'Grupo': 'Nettai', 'n_emp': 'Nettai',
             'bandeira': 'Honda', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        63: {'Grupo': 'Leva', 'n_emp': 'Leva Ipatinga',
             'bandeira': 'Renault', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        64: {'Grupo': 'Leva', 'n_emp': 'Leva Itabira',
             'bandeira': 'Renault', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        65: {'Grupo': 'Marlin/Tropical', 'n_emp': 'Tropical Fiat',
             'bandeira': 'Fiat', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        66: {'Grupo': 'Marlin/Tropical', 'n_emp': 'Tropical Multimarcas',
             'bandeira': 'Multimarcas', 'id_sac': '2',
             'sac': 'Dealernet Workflow'},
        67: {'Grupo': 'Marlin/Tropical', 'n_emp': 'Marlin Renault',
             'bandeira': 'Renault', 'id_sac': '2',
             'sac': 'Dealernet Workflow'},
        68: {'Grupo': 'Marlin/Tropical', 'n_emp': 'Marlin Nissan',
             'bandeira': 'Nissan', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        69: {'Grupo': 'Marlin/Tropical', 'n_emp': 'Marlin Multimarcas',
             'bandeira': 'Multimarcas', 'id_sac': '2',
             'sac': 'Dealernet Workflow'},
        70: {'Grupo': 'Rodaleve', 'n_emp': 'Rodaleve',
             'bandeira': 'Renault', 'id_sac': '8', 'sac': 'NBS'},
        71: {'Grupo': 'Guima', 'n_emp': 'Guima',
             'bandeira': 'Atitude', 'id_sac': '7', 'sac': 'NBS'},
        72: {'Grupo': 'Amauto', 'n_emp': 'Amauto Mitsubishi',
             'bandeira': 'Mitsubishi', 'id_sac': '6', 'sac': 'NBS'},
        73: {'Grupo': 'Amauto', 'n_emp': 'Dubai Nissan',
             'bandeira': 'Nissan', 'id_sac': '7', 'sac': 'NBS'},
        74: {'Grupo': 'Amauto', 'n_emp': 'Grand Cite Renault',
             'bandeira': 'Renault', 'id_sac': '3', 'sac': 'NBS'},
        75: {'Grupo': 'Cycosa', 'n_emp': 'Cycosa HMB',
             'bandeira': 'Atitude', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        76: {'Grupo': 'Cycosa', 'n_emp': 'Cycosa Imports',
             'bandeira': 'Atitude', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        77: {'Grupo': 'Saman', 'n_emp': 'Cycosa GWM Maceió',
             'bandeira': 'Atitude', 'id_sac': '9', 'sac': 'NBS'},
        78: {'Grupo': 'Saman', 'n_emp': 'Cycosa GWM Aracaju',
             'bandeira': 'Atitude', 'id_sac': '9', 'sac': 'NBS'},
        79: {'Grupo': 'Saman', 'n_emp': 'Sevel Aracaju',
             'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        80: {'Grupo': 'Saman', 'n_emp': 'Serigy',
             'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        81: {'Grupo': 'Autobel', 'n_emp': 'Autobel',
             'bandeira': 'VW', 'id_sac': '4', 'sac': 'Bravos/Apollo'},
        82: {'Grupo': 'Paraguassu', 'n_emp': 'Retirauto',
             'bandeira': 'GM', 'id_sac': '3', 'sac': 'NBS'},
        83: {'Grupo': 'Paraguassu', 'n_emp': 'Paraguassu Feira (V84)',
             'bandeira': 'GM', 'id_sac': '3', 'sac': 'NBS'},
        84: {'Grupo': 'Paraguassu', 'n_emp': 'Paraguassu Feira SR (V81)',
             'bandeira': 'GM', 'id_sac': '3', 'sac': 'NBS'},
        85: {'Grupo': 'Paraguassu', 'n_emp': 'Paraguassu Serrinha (V72)',
             'bandeira': 'GM', 'id_sac': '3', 'sac': 'NBS'},
        86: {'Grupo': 'Paraguassu', 'n_emp': 'Paraguassu Alagoinhas (V86)',
             'bandeira': 'GM', 'id_sac': '3', 'sac': 'NBS'},
        87: {'Grupo': 'Paraguassu', 'n_emp': 'Paraguassu SAJ (V95)',
             'bandeira': 'GM', 'id_sac': '3', 'sac': 'NBS'},
        88: {'Grupo': 'Niscar', 'n_emp': 'Niscar Select',
             'bandeira': 'Nissan', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        89: {'Grupo': 'Niscar', 'n_emp': 'Niscar Patos',
             'bandeira': 'Nissan', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        90: {'Grupo': 'Niscar', 'n_emp': 'BPCar',
             'bandeira': 'Nissan', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        91: {'Grupo': 'Cunha Guedes', 'n_emp': 'Guebor Bonocô',
             'bandeira': 'Toyota', 'id_sac': '5', 'sac': 'Dealernet Workflow'},
        92: {'Grupo': 'Cunha Guedes', 'n_emp': 'Guebor SAJ',
             'bandeira': 'Toyota', 'id_sac': '5', 'sac': 'Dealernet Workflow'},
        93: {'Grupo': 'Autobel', 'n_emp': 'AF Autobel',
             'bandeira': 'VW', 'id_sac': '4', 'sac': 'Bravos/Apollo'},
        94: {'Grupo': 'Amauto', 'n_emp': 'Amauto Kia',
             'bandeira': 'Kia', 'id_sac': '7', 'sac': 'NBS'},
        95: {'Grupo': 'Da Fonte', 'n_emp': 'Da Fonte',
             'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        96: {'Grupo': 'Contorno', 'n_emp': 'Contorno',
             'bandeira': 'GM', 'id_sac': '9', 'sac': 'NBS'},
        97: {'Grupo': 'Rodaleve', 'n_emp': 'Rodaleve Jequié',
             'bandeira': 'Renault', 'id_sac': '8', 'sac': 'NBS'},
        98: {'Grupo': 'Rodaleve', 'n_emp': 'Ippon VC',
             'bandeira': 'Honda', 'id_sac': '8', 'sac': 'NBS'},
        99: {'Grupo': 'Rodaleve', 'n_emp': 'Ippon Itabuna',
             'bandeira': 'Honda', 'id_sac': '8', 'sac': 'NBS'},
        100: {'Grupo': 'Paraguassu', 'n_emp': 'Avanta',
              'bandeira': 'Kia', 'id_sac': '3', 'sac': 'NBS'},
        101: {'Grupo': 'Guima', 'n_emp': 'Guima Bajaj',
              'bandeira': 'Bajaj', 'id_sac': '7', 'sac': 'NBS'},
        102: {'Grupo': 'Rollemberg', 'n_emp': 'Autojin',
              'bandeira': 'Geely', 'id_sac': '2', 'sac': 'Dealernet Workflow'},
        103: {'Grupo': 'Autobel', 'n_emp': 'Audi Campo Grande',
              'bandeira': 'Audi', 'id_sac': '4', 'sac': 'Bravos/Apollo'},
        104: {'Grupo': 'Autobel', 'n_emp': 'Audi Cuiabá',
              'bandeira': 'Audi', 'id_sac': '4', 'sac': 'Bravos/Apollo'},
        105: {'Grupo': 'Linkie', 'n_emp': 'Linkie_105',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        106: {'Grupo': 'Linkie', 'n_emp': 'Linkie_106',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        107: {'Grupo': 'Linkie', 'n_emp': 'Linkie_107',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        108: {'Grupo': 'Linkie', 'n_emp': 'Linkie_108',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        109: {'Grupo': 'Linkie', 'n_emp': 'Linkie_109',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        110: {'Grupo': 'Linkie', 'n_emp': 'Linkie_110',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        111: {'Grupo': 'Linkie', 'n_emp': 'Linkie_111',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        112: {'Grupo': 'Linkie', 'n_emp': 'Linkie_112',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        113: {'Grupo': 'Linkie', 'n_emp': 'Linkie_113',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        114: {'Grupo': 'Linkie', 'n_emp': 'Linkie_114',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'},
        115: {'Grupo': 'Linkie', 'n_emp': 'Linkie_115',
              'bandeira': 'Atitude', 'id_sac': '99', 'sac': 'Outros'}
    }
    return d_e


def obter_cod_emp(dicionario: Dict, nome_empresa: str) -> int:
    for codigo, dados in dicionario.items():
        if dados.get('n_emp') == nome_empresa:
            return codigo
    return 0  # Retorna 0 caso não encontre


def read_dictionary(id_emp: int, year: int, month: int, ext_out: str) -> Tuple:
    achou = False
    n_emp = 'Linkie'
    grupo = 'Linkie'
    bandeira = 'Consultoria'
    id_sac = 0
    sac = 'Linkie'
    index_c = 0
    sac_status = False
    arq_out: str = 'Não definido'
    mens_4: str = ''

    d_e = dictionary_emp()

    if id_emp in d_e:
        achou = True
        cliente = d_e[id_emp]
        n_emp = cliente['n_emp']
        grupo = cliente['Grupo']
        bandeira = cliente['bandeira']
        id_sac = int(cliente['id_sac'])
        sac = cliente['sac']
        index_c = id_sac
        # Definir nome do arquivo de saída
        filial = '_' + n_emp.replace(' ', '_') + ext_out
        arq_out = f'{year}_{month:02}{filial}'
        # Verifica se o Sistema de Automação existe
        sac_existir = get_sac(id_sac)
        if sac_existir[0]:
            sac_status = True
            # Substitui o nome pelo nome que consta em get_sac
            # Com isso o nome do SAC na tabela de clientes é desnecessário
            sac = sac_existir[1]
        else:
            mens_4: str = f'[Alerta]: {n_emp} existe, mas o SAC {id_sac} - {sac} não.'
            sac_status = False
    else:
        mens_4: str = f'Empresa com código {id_emp} não encontrada.'

    return (achou, index_c, n_emp, grupo, bandeira,
            id_sac, sac, sac_status, arq_out, mens_4)


def mapear_ambiente(arq_log) -> Tuple:
    var_uuid = uuid.uuid4()
    LOCAL_ATUAL = os.getcwd()
    HOME_USER = os.environ.get('HOMEPATH')
    DIR_DOWNLOAD = os.path.join(os.path.expanduser("~"), "Downloads")
    PATH_CONFIG_ARQ = os.path.join(DIR_DOWNLOAD, arq_log)
    date_info = get_date_time()
    data_hora = date_info[2]
    mens_m = f'{data_hora} - Chave Linkie (2024): {var_uuid}\n'
    mens_l = f'{data_hora} - Licença de uso para clientes Linkie. \n' + mens_m
    mens_5: str = ''
    log_criado: bool = False
    if os.path.exists(DIR_DOWNLOAD) and os.path.isdir(DIR_DOWNLOAD):
        if os.path.isfile(PATH_CONFIG_ARQ):
            size_arq = os.path.getsize(PATH_CONFIG_ARQ)
            size_limite = 1024 * 500
            # Ler o conteúdo atual do arquivo
            if size_arq < (size_limite):
                with open(PATH_CONFIG_ARQ, 'r') as f:
                    conteudo_atual = f.read()
            else:
                mens_0 = f'{data_hora} - Arquivo Reinicializado'
                conteudo_atual = mens_0 + f' com {size_arq} bytes.\n' + mens_l

            with open(PATH_CONFIG_ARQ, 'w') as f:
                log_criado: bool = True
                f.write(f'{data_hora} - {PATH_CONFIG_ARQ} Existe. ')
                f.write(f'Tamanho: {size_arq} bytes.\n')
                # Obter data da última modificação do arquivo
                data_criacao = datetime.fromtimestamp(
                    os.path.getctime(PATH_CONFIG_ARQ))
                data_modificacao = datetime.fromtimestamp(
                    os.path.getmtime(PATH_CONFIG_ARQ))
                mens_1 = f'{data_hora} - Modificado :{data_modificacao}. '
                mens_2 = f'Criado :{data_criacao}\n'
                f.write(mens_1)
                f.write(mens_2)
                f.write(mens_l)
                f.write((len(mens_1)+len(mens_2)-1)*'-'+'\n')
                f.write(conteudo_atual)
        else:
            with open(PATH_CONFIG_ARQ, 'w') as f:
                log_criado: bool = True
                f.write(f'{data_hora} - {PATH_CONFIG_ARQ} ')
                # Obter a data da criação:
                data_criacao = datetime.fromtimestamp(
                    os.path.getctime(PATH_CONFIG_ARQ))
                f.write(f'Criado :{data_criacao}\n')
                mens_3 = f'{data_hora} - Local de execução: '
                mens_4 = f'{LOCAL_ATUAL}, Home: {HOME_USER}\n'
                f.write(mens_3 + mens_4 + mens_l)
                f.write((len(mens_3)+len(mens_4)-1)*'-'+'\n')
    else:
        mens_5: str = f'Pasta {DIR_DOWNLOAD} não existe. Arquivo {arq_log} não criado.'

    return (log_criado, mens_5)
