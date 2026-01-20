import csv
import os

# > Objetivo: Converter o arquivo razão NBS salvo como csv para um novo
# > arquivo csv, mas com um leiaute que permita filtrar melhor os dados.
# > Inclusive elimina os caracteres ponto e vírgula excedentes digitados
# > no histórico e elimina algumas linhas desnecessárias.

# ! Criado: 17/08/2024 02:32
# * Última alteração: 18/08/2024 08/20 (Unificado aos conversores)


def process_line(line, sepini, sepend, sepnew, line_maintain):
    if any(line.startswith(prefix) for prefix in line_maintain):
        parts = line.split(';')
        left = parts[:sepini]
        middle = sepnew.join(parts[sepini:-sepend])
        right = parts[-sepend:]
        return ';'.join(left + [middle] + right)
    return line


def conv_razao_nbs_f2(arquivo_in, arquivo_out, sep_current) -> None:
    with open(arquivo_in, 'r', encoding='utf-8') as file:
        reader = csv.reader(file, delimiter=sep_current)
        for row in reader:
            line = sep_current.join(row)


def conv_razao_nbs(arquivo_in, arquivo_out, sepini, sepend,
                   sep_current, sepnew) -> None:
    '''
    Converte o Razão contábil do NBS gerado como csv
    E se houver no "Histórico" possíveis caracteres ";" os substitui 
    por "." para evitar erro de criar colunas à mais quando abrir pelo
    excel.
    Elimina algumas linhas desnecessárias, como a repetição da linha de
    cabeçalho, linhas de totalização linhas de saldo inicial...
    Mantem as linhas que contem a Conta Contábil e a do Centro de Custo
    para ser usada com a função que vai acertar estes campos
    '''

    header_start = 'DATA;EMP;HISTORICO;CTA_PARTIDA;CTAPART_CCUSTO;LOTE;'
    header_end = 'LAN_CONTABIL;VALOR_DEBITO;VALOR_CREDITO;SALDO;'
    default_header = header_start + header_end
    # Linhas que comecem com estes caracteres não serão alteradas por
    # não haver caracteres ";" excedentes ou por não conterem os lançamentos
    # propriamente ditos, ou serão excluídas depois ou serão utilizadas
    # temporariamente para poder pegar o código da conta contábil ou o
    # Centro de Custo
    line_not_chaged = [';', 'Empresas', 'Retirauto', 'Raz', 'Conta',
                       'CCusto', ';;Saldo', '---', 'T o t a l']
    # Linhas que comecem com dígitos de 0-9 ou com os caracteres definidos
    # serão mantidas e se contiverem separadores excedentes estes serão
    # excluídos. Estas são as linhas que contém os lançamentos propriamente
    # ditos e onde constam os históricos que podem conter o caracter ";"
    # excedentes que precisam ser eliminados para evitar criação de colunas
    # que fariam o arquivo ficar incoerente
    line_maintain = [str(i) for i in range(10)] + ['casa', 'teste']
    # Linhas que comecem com estes caracteres serão excluídas
    line_delete = [';', 'Retirauto', 'Raz', ';;Saldo', '---', 'T o t a l']
    # Linhas com menos caracteres que este valor serão excluídas
    qtde_caracter = 40

    # Nome do arquivo temporário que será criado
    nome_out, ext_out = os.path.splitext(arquivo_in)
    temp_out = '_temp'
    arquivo_out_temp = nome_out + temp_out + ext_out

    processed_lines = []
    default_header_found = False

    with open(arquivo_in, 'r', encoding='ansi') as file:
        reader = csv.reader(file, delimiter=sep_current)
        for row in reader:
            line = sep_current.join(row)

            # Não salvar linhas com menos caracteres que qtde_caracter
            if len(line) < qtde_caracter:
                continue

            # Não salvar linhas que começam com line_delete
            if any(line.startswith(prefix) for prefix in line_delete):
                continue

            # Verifica se é o header default e só salva a primeira vez
            if line == default_header:
                if not default_header_found:
                    processed_lines.append(line)
                    default_header_found = True
                continue

            # Se a linha começar com line_not_chaged, não altera.
            if any(line.startswith(prefix) for prefix in line_not_chaged):
                processed_lines.append(line)
                continue

            # Processa as linhas que começam com line_maintain
            if any(line.startswith(prefix) for prefix in line_maintain):
                line = process_line(line, sepini, sepend,
                                    sepnew, line_maintain)

                # Salva a linha processada
                processed_lines.append(line)

    with open(arquivo_out_temp, 'w', encoding='utf-8') as file:
        for line in processed_lines:
            file.write(line + '\n')

    # conv_razao_nbs_f2(arquivo_out_temp, arquivo_out, sep_current)
