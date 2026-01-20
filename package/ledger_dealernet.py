import os
import locale
import pandas as pd
from package import get_date_time

# Retirado para poder usar a compilação com unconsole
# Nenhum programa ou função vai usar a função print(s)
# sys.stdout.reconfigure(encoding='utf-8')

locale.setlocale(locale.LC_ALL, '')

# > Objetivo: Converter o arquivo razão Dealernet salvo como csv para um novo
# > arquivo csv, mas com um leiaute que permita filtrar melhor os dados.

# ! Criado: 05/02/2022 15:12
# * Última alteração: 30/06/2024 11:24 (Juntei ao processo da Linkie)

# ? Definir se vai usar o PySimpleGui ou TKinter

# - A variável nome_arquivo deve ter o nome do arquivo csv sem extensão

# Note: Uma anotação

# Variáveis gerais do programa
# Todo Falta verificar se estas variáveis não podem ser transferidas
# Todo via chamada da função principal conv_razao_dealernet
# Todo algumas já transferi ou eleiminei
pasta_atual = os.getcwd()  # Mostra o nome completo do diretório atual
tipo_arquivo = '.csv'
file_summary = 'file_summary.txt'
# nome_arquivo = 'RCO001_RazaoContabil_CentroResultado_5_Guebor'
# nome_arquivo = 'RCO001_RazaoContabil_CentroResultado_Yang'
# nome_arquivo = 'RCO001_RazaoContabil_CentroResultado_Revisa'
# arquivo_csv_atual = nome_arquivo + tipo_arquivo
# arquivo_csv_output = nome_arquivo + '_output' + tipo_arquivo
# arquivo_csv = os.path.join(pasta_atual, arquivo_csv_atual)
caracteres_validos = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '0']
# delimitador = ';'
centro_resultado = ''
conta = ''
ajustar = 0
total_debit = 0.00
total_credit = 0.00


def convert_locale(value) -> str:
    value_l = locale.format_string('%.2f', value, 1)

    return value_l


# Função para converter os valores com separadores de milhar e decimal
def convert_to_float(value) -> float:
    # Remove o separador de milhar
    value = value.replace('.', '')
    # Substitui o separador decimal por ponto
    value = value.replace(',', '.')
    # Converte para float e depois para int (considerando que estamos lidando com centavos)

    return float(value)


def how_to_generate() -> str:
    l_01 = 'Gerar o razão contábil no Dealernet Workflow e salvar'
    l_02 = 'em formato excel.\n'
    l_03 = 'Seleciona a opção Razão Contábil x Centro de Responsabilidade.\n'
    l_04 = 'Clica no botão EXCEL da primeira tela.\n'
    l_05 = 'Abrir o arquivo em excel e salvar como .csv.\n'
    l_06 = 'Na opção Salvar Como do Excel:\n'
    l_07 = 'Salvar como "CSV UTF-8 (separado por virgula) (*.csv)"\n'
    l_08 = 'Não usar csv do MS-DOS porque gera caracteres que dão erro\n'
    help_text = l_01+l_02+l_03+l_04+l_05+l_06+l_07+l_08

    return help_text


def record_summary(arq_atual: str,
                   arq_output: str,
                   num_linha: int,
                   num_linhas_gravadas: int,
                   total_debit: float,
                   total_credit: float) -> None:

    date_time = get_date_time()
    ext_resumo = '_resumo.txt'
    file_summary = arq_atual + ext_resumo
    total_debit_l = locale.format_string('%.2f', total_debit, 1)
    total_credit_l = locale.format_string('%.2f', total_credit, 1)
    l_01 = 80*'-' + '\n'
    # l_02 = f'{date_time[0]}\n'
    l_02 = f'{date_time[0]:%d/%m/%y (%H:%M:%S)}\n'
    l_03 = f'Em {arq_atual} lidas: {num_linha} linhas.\n'
    l_04 = f'Em {arq_output} gravadas: {num_linhas_gravadas} linhas.\n'
    l_05 = f'Total Débito (R$): {total_debit_l:>5}\n'
    l_06 = f'Total Crédito(R$): {total_credit_l:>5}\n'
    new_line = l_01 + l_02 + l_03 + l_01 + l_04 + l_05 + l_06

    heelp_text = how_to_generate()

    with open(file_summary, 'w', encoding='utf-8') as txt_file:
        txt_file.write(new_line)
        txt_file.write(l_01)
        txt_file.write(heelp_text)


def find_delimiter(line: str, char_dem: str) -> list:
    """Localiza todas as posições do caracter delimitador na linha fornecida.

    Args:
        line (str): Linha onde o caracter delimitador deve ser procurado.
        delimitador (str): caractere delimitador a procurar.

    Returns:
        list: Retorna uma linha com as posições localizadas
    """

    lista = []
    for position, caractere in enumerate(line):
        if (caractere == char_dem):
            lista.append(position)
    return lista


def transforme_line(line: str, lista: list, terceiro_caractere: str) -> list:
    lista_termos = []

    # Com * é a linha onde consta a conta e sua descrição
    if terceiro_caractere == '*':
        lista_termos.append(line[lista[0]+1:lista[1]])
        lista_termos.append(line[lista[1]+1:lista[2]])
        lista_termos.append(line[lista[2]+1:lista[3]])
        lista_termos.append(line[lista[3]+1:lista[4]])
        lista_termos.append(line[lista[4]+1:lista[5]])
        lista_termos.append(line[lista[5]+1:lista[6]])
        lista_termos.append(line[lista[6]+1:lista[7]])
        lista_termos.append(line[lista[7]+1:lista[8]])
        lista_termos.append(line[lista[8]+1:lista[9]])
        lista_termos.append(line[lista[9]+1:lista[10]])
        lista_termos.append(line[lista[10]+1:].replace('\n', ''))
    else:
        # Linha com os lançamentos
        lista_termos.append(line[lista[0]+1:lista[1]])
        lista_termos.append(line[lista[1]+1:lista[2]])
        lista_termos.append(line[lista[2]+1:lista[3]])
        lista_termos.append(line[lista[3]+1:lista[4]])
        lista_termos.append(line[lista[4]+1:lista[5]])
        lista_termos.append(line[lista[5]+1:lista[6]])
        lista_termos.append(line[lista[6]+1:lista[7]])
        lista_termos.append(line[lista[7]+1:lista[8]])
        lista_termos.append(line[lista[8]+1:lista[9]])
        lista_termos.append(line[lista[9]+1:lista[10]])
        lista_termos.append(line[lista[10]+1:lista[11]])
        lista_termos.append(line[lista[11]+1:lista[12]])
        lista_termos.append(line[lista[12]+1:lista[13]])
        lista_termos.append(line[lista[13]+1:lista[14]])
        lista_termos.append(line[lista[14]+1:lista[15]])
        lista_termos.append(line[lista[15]+1:lista[16]])
        lista_termos.append(line[lista[16]+1:lista[17]])
        lista_termos.append(line[lista[17]+1:lista[18]])
        lista_termos.append(line[lista[18]+1:lista[19]])
        lista_termos.append(line[lista[19]+1:lista[20]])
        lista_termos.append(line[lista[20]+1:].replace('\n', ''))

    return lista_termos


def conv_razao_dealernet(arquivo_csv_atual: str,
                         arquivo_csv_output: str,
                         char_dem: str) -> None:

    # Não utilizei encoding, mas arquivo está em formato ANSI
    with open(arquivo_csv_output, 'w', newline='') as new_file:
        new_file.write('emp;data;cod_dep;departamento;conta;' +
                       'desc_conta;débito;crédito;histórico;' +
                       'tp;doc;num_lote_item;movimento\n')
    # Note: O campo "movimento" foi incluído por que no arquivo csv
    # Note: gerado, ao final de cada linha fica um caracter ";" extra
    # Note: o que gera uma suposta coluna extra vazia.
    # Note: E vou precisar mesmo da coluna movimento mais tarde.
    # Note: Deixei o comentário aqui para me lembrar desse problema.

        with open(arquivo_csv_atual, 'r', encoding='utf-8') as csv_file:
            # csv_reader = csv.reader(csv_file, delimiter=char_dem)
            num_linha = 0
            num_linhas_gravadas = 0
            ajustar = 0
            inicio_linha_cr = 'A definir'
            total_debit = 0
            total_credit = 0
            centro_resultado = ''
            conta = ''
            for line in csv_file:
                num_linha += 1
                if num_linha == 1:
                    # Note: Quando gerei o da Guebor Comércio e salvo como csv
                    # Note: ele sempre salva com um ponto e virgula a mais no
                    # Note: inicio de todas as linhas, fazendo com que a
                    # Note: posição de todos os campos mudem em uma unidade
                    # Note: por isso, se a primeira linha começar com ponto e
                    # Note: virgula ajustar = 1 senão = 0
                    if line.startswith(';'):
                        ajustar = 1
                        # linha Centro Resultado com 1 caractere a mais
                        inicio_linha_cr = ';;;;;;;;CR: '
                    else:
                        # linha Centro Resultado com 1 caractere a menos
                        inicio_linha_cr = ';;;;;;;CR: '
                        ajustar = 0

                cr = line[0:11+ajustar]
                terceiro_caractere = line[1+ajustar:2+ajustar]
                if cr == inicio_linha_cr:
                    # Linha do Centro de Resultado
                    centro_resultado = line[11+ajustar:].replace(
                        ';', '').replace('\n', '').replace(' - ', ';')
                    centro_resultado = centro_resultado

                if terceiro_caractere == '*':
                    # Linha da conta
                    list_position = find_delimiter(line, char_dem)
                    linha_lista = (transforme_line(
                        line, list_position, terceiro_caractere))
                    conta = linha_lista[0+ajustar].replace(
                        '***  Conta: ', '') + ';' +\
                        linha_lista[8+ajustar].strip()

                if terceiro_caractere in caracteres_validos:
                    # Linha com os lançamentos
                    num_linhas_gravadas += 1
                    list_position = find_delimiter(line, char_dem)
                    linha_lista = (transforme_line(
                        line, list_position, terceiro_caractere))
                    # Se o débito estiver vazio preenche com zero
                    if linha_lista[12+ajustar] == '':
                        linha_lista[12+ajustar] = '0'
                    else:
                        total_debit += float(
                            linha_lista[12 + ajustar].replace(
                                '.', '').replace(',', '.'))
                    # Se o crédito estiver vazio preenche com zero
                    if linha_lista[14+ajustar] == '':
                        linha_lista[14+ajustar] = '0'
                    else:
                        total_credit += float(
                            linha_lista[14 + ajustar].replace(
                                '.', '').replace(',', '.'))
                    # Linha a ser salva separando com ponto e virgula
                    new_line = linha_lista[6+ajustar] + char_dem +\
                        linha_lista[0+ajustar] + char_dem + \
                        centro_resultado + char_dem + conta + char_dem + \
                        linha_lista[12+ajustar] + char_dem + \
                        linha_lista[14+ajustar] + char_dem + \
                        linha_lista[8+ajustar] + char_dem + \
                        linha_lista[3+ajustar][0:2] + char_dem + \
                        linha_lista[7+ajustar] + char_dem + \
                        linha_lista[3+ajustar] + char_dem + '\n'
                    new_file.write(new_line)

    # Gravar arquivo texto com Resumo dos valores do Razão
    record_summary(arquivo_csv_atual, arquivo_csv_output, num_linha,
                   num_linhas_gravadas, total_debit, total_credit)

    # Salvar o arquivo csv em excel
    arq_out = arquivo_csv_output.split('.')
    arq_out = arq_out[0] + '.xlsx'
    df = pd.read_csv(arquivo_csv_output,
                     delimiter=char_dem,
                     index_col=None,
                     encoding='ansi')

    # Converta as colunas 'débito' e 'crédito' para float
    # '03/12 - Convertendo valores para float...
    df['débito'] = df['débito'].apply(convert_to_float)
    df['crédito'] = df['crédito'].apply(convert_to_float)
    # 04/12 - Calculando o movimento...
    df['movimento'] = df['débito'] - df['crédito']
    # 05/12 - Criando a coluna grupo...
    # Criar a coluna grupo com o primeiro caracter da conta
    # Note: Para o razão da Galloti o grupo vai de 0:3
    # Todo: tem que colocar isso como parâmetro
    df['grupo'] = df['conta'].str[0:3]
    # 06/12 - Convertendo a data e criando colunas mês ano...
    # Convertendo a coluna 'data' para o formato datetime
    df['data'] = pd.to_datetime(df['data'], format='%d/%m/%Y')
    df['mês_n'] = df['data'].dt.month
    df['mês'] = df['data'].dt.month_name(locale='pt_BR').str.upper()
    df['ano'] = df['data'].dt.year
    # Formatando a coluna 'data' para string no formato desejado
    df['data'] = df['data'].dt.strftime('%d/%m/%Y')
    # 07/12 - Selecionando as colunas...
    col_end = ['emp', 'mês_n', 'mês', 'ano', 'data', 'departamento',
               'conta', 'grupo', 'desc_conta', 'débito', 'crédito',
               'movimento', 'histórico', 'tp']
    df = df[col_end]
    # 08/12 - Gravando o xlsx final...
    df.to_excel(arq_out, sheet_name='razão', engine='openpyxl', index=False)

    # 09/12 - Criando sumário com Groupby...
    # Group by 'emp', 'mês', and 'ano', and sum the 'movimento' column
    grouped_df = df.groupby(['emp', 'mês_n', 'ano'])['movimento'].sum().reset_index()
    grouped_df['movimento'] = grouped_df['movimento'].apply(convert_locale)
    # Save the grouped data to a text file
    output_file_path = 'grouped_summary.csv'
    grouped_df.to_csv(output_file_path, index=False, sep=';', encoding='ansi')

    # 10/12 - Criando sumário com Groupby com grupo conta...
    # Group by 'emp', 'mês', and 'ano', and sum the 'movimento' column
    grouped_df = df.groupby(['emp', 'mês_n', 'ano', 'grupo'])['movimento'].sum().reset_index()
    grouped_df['movimento'] = grouped_df['movimento'].apply(convert_locale)
    # Save the grouped data to a text file
    output_file_path = 'grouped_summary_grupo.csv'
    grouped_df.to_csv(output_file_path, index=False, sep=';', encoding='ansi')

    # 11/12 - Criando sumário com Groupby com departamento...
    # Group by 'emp', 'mês', and 'ano', and sum the 'movimento' column
    grouped_df = df.groupby(['emp', 'departamento', 'mês_n', 'ano', 'grupo'])['movimento'].sum().reset_index()
    grouped_df['movimento'] = grouped_df['movimento'].apply(convert_locale)
    # Save the grouped data to a text file
    output_file_path = 'grouped_summary_grupo_depto.csv'
    grouped_df.to_csv(output_file_path, index=False, sep=';', encoding='ansi')
