import pandas as pd
import glob
import sys
import os
from typing import Tuple
from package import funcger


def bal_bravos_apollo(arquivo_in: str,
                      arquivo_out: str,
                      current_month: int,
                      current_year: int,
                      number_of_char: int,
                      data_origin: str,
                      character_of_depart: str,
                      conversion_target: int,
                      cod_emp: int,
                      m_extenso: bool) -> Tuple:
    check_conversion = False
    mens_5: str = ''
    if conversion_target == 1:

        arquivo_in = arquivo_in

        # Lista de arquivos CSV na pasta
        arquivos_csv = glob.glob('*.csv')

        # Criar um DataFrame vazio
        # df = pd.DataFrame()

        # Colunas no formato compatível com o DRG antigo
        colunas = ['emp', 'mes', 'ano', 'origem', 'histórico',
                   'DES_CENTRO_CUSTO', 'CONTA_EDITADA',
                   'DES_CONTA', 'MOVIMENTACAO', 'view']

        number_of_char = number_of_char
        character_of_depart = character_of_depart
        # Iterar sobre os arquivos CSV e concatenar ao DataFrame final
        # for arquivo in arquivos_csv:
        file_e = funcger.check_if_file_exists(arquivo_in)
        if file_e[0]:
            # Leia o arquivo CSV usando ponto e vírgula como separador e
            # ISO-8859-1 como encoding
            df = pd.read_csv(arquivo_in, sep=';', encoding='ISO-8859-1',
                             decimal=',')
        else:
            mens_5: str = f'ALERTA:{arquivo_in} não localizado. Conversão cancelada.'
            sys.exit(1)

        # Adicione uma coluna 'arquivo' com o nome do arquivo
        # Não usa no final, foi somente para o período de teste
        # quando gerei os arquivos de vários meses do cliente
        # para conferir se estava pegando tudo certo
        df['arquivo'] = arquivo_in

        # Para o caso de quando é empresa nova e vai converter
        # vários meses, sendo que o nome dos arquivos tem que estar
        # no formato YYYY_MM.csv
        # pegar_ano_mes_do_nome_do_arquivo = False
        # if pegar_ano_mes_do_nome_do_arquivo:
        #     # Caso no nome do arquivo seja YYYY_MM.csv, remover a extensão
        #     ano_mes = os.path.splitext(arquivo)[0]
        #     # ano, mes, empx, empn = ano_mes.split('_')
        #     ano, mes, = ano_mes.split('_')
        #     df_temp['ano'] = ano
        #     df_temp['mes'] = mes
        # else:
        df['ano'] = current_year
        df['mes'] = current_month

        # Exclua colunas não nomeadas
        df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

        # Concatenar ao DataFrame final
        # Só concatenava quando convertia vários arquivos num for
        # df = pd.concat([df, df_temp], ignore_index=True)

        # Removendo as colunas desnecessárias
        df.drop(columns=['CENTRO_CUSTO', 'CONTA', 'SALDO_ANTERIOR',
                         'DEBITO', 'CREDITO', 'SALDO_ATUAL',
                         'arquivo'], inplace=True)

        # Inicializando as novas colunas
        df['origem'] = data_origin
        df['histórico'] = ''
        df['view'] = 'Atual'
        df['emp'] = cod_emp

        # Renomear colunas para padrão DRG 2.0
        df = df.rename(columns={'DES_CENTRO_CUSTO': 'centro_custo_bal',
                                'CONTA_EDITADA': 'conta',
                                'DES_CONTA': 'des_conta',
                                'MOVIMENTACAO': 'movimento'})

        # Colunas como devem ser ordenadas
        colunas_n = ['emp', 'mes', 'ano', 'origem', 'histórico',
                     'centro_custo_bal', 'conta',
                     'des_conta', 'movimento', 'view']

        # Reordenando as colunas
        df = df.reindex(columns=colunas_n)

        # Aplicar a função se mes_ext for True
        if m_extenso:
            df = funcger.mes_ext('mes', df)

        # Salvar o DataFrame final em um arquivo Excel usando openpyxl
        df.to_excel(arquivo_out, sheet_name='balancetes',
                    index=False, engine='openpyxl')
        check_conversion = True

        # Formatar a guia Balancete
        funcger.format_guia_balancete(df, arquivo_out)

        # Gravar o Resumo
        funcger.criar_resumo(df, arquivo_out)

        # Gravar as propriedades no arquivo
        funcger.record_properties(arquivo_out)

    return (check_conversion, arquivo_out)
