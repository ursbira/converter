import pandas as pd
import sys
from typing import Tuple
from package import funcger


def bal_nbs(arquivo_in: str,
            arquivo_out: str,
            current_month: str,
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

        # Carregar o arquivo Excel
        file_e = funcger.check_if_file_exists(arquivo_in)
        if file_e[0]:
            # df = pd.read_excel(arquivo_in, engine='openpyxl')
            df = pd.read_excel(arquivo_in, header=2, engine='openpyxl')
        else:
            mens_5: str = f'ALERTA:{arquivo_in} não localizado. Conversão cancelada.'
            sys.exit(1)

        colunas = ['emp', 'mes', 'ano', 'origem', 'histórico',
                   'centro_custo_bal', 'conta',
                   'des_conta', 'movimento', 'view']

        nome_coluna = {'Código da Conta': 'conta',
                       'Nome da Conta': 'des_conta',
                       'Movimento do Mes': 'movimento'}

        # Em 21/02/2025 retirei a funcionalidade de converter o departamento
        # porque no DRG 2.1 na guia CCusto já faz a conversão.
        # depto_drg = {'Veiculos Novos': 'VEÍCULOS NOVOS',
        #              'Veiculos Usados': 'VEÍCULOS SEMINOVOS',
        #              'Pecas': 'PEÇAS',
        #              'AC': 'ACESSÓRIOS',
        #              'Mecanica': 'ASSISTÊNCIA TÉCNICA',
        #              'Funilaria': 'ASSISTÊNCIA TÉCNICA',
        #              'Consorcio': 'CONSÓRCIO',
        #              'ADMINISTRAC?O': 'ADMINISTRAÇÃO',
        #              'VENDA DIRETA': 'LICITAÇÃO'}

        # Inicializando as novas colunas
        df['c_depto'] = ''
        df['centro_custo_bal'] = ''
        df['mes'] = current_month
        df['ano'] = current_year
        df['origem'] = data_origin
        df['histórico'] = ''
        df['view'] = 'Atual'

        # Variáveis para o código da empresa
        df['emp'] = cod_emp

        # Filtrando as colunas que não têm 'Unnamed' no nome
        df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

        # Remover colunas que contêm o símbolo '%'
        df = df.loc[:, ~df.columns.str.contains('%')]

        # Removendo as colunas desnecessárias
        df.drop(columns=['Saldo Atual', 'c_depto'], inplace=True)

        # Renomear as colunas
        df = df.rename(columns=nome_coluna)

        # Manter apenas as linhas onde a coluna 'Conta' não está vazia ou
        # contém apenas espaços em branco
        df = df[df['conta'].notna() & (df['conta'].str.strip() != '')]

        # Reordenando as colunas
        df = df.reindex(columns=colunas)

        # Iterar o df e atualizar o departamento na coluna centro_custo_bal
        nome_depto = None

        # Iterar sobre as linhas do DataFrame
        for index, row in df.iterrows():
            # ! Alteração dia 11/09/2025
            # conta_length = len(str(row['conta']))
            # if conta_length != number_of_char:
            # Alterei para não pegar quando tiver o caracter "." que
            # ocorre na Rodaleve que o balancete vem com as contas
            # mestras e as analíticas e confundi com a linha que tem
            # o código e o nome do departamento. E para resolver para
            # a Rodaleve e a Paraguassu basta pegar o departamento
            # quando a coluna conta não tiver o caractere "." e não com
            # base na quantidade de caracteres.

            if '.' not in str(row['conta']):
                # Atualizar nome_depto com o valor da coluna des_conta
                # Independentemente de gerar o balancete com as contas
                # mestras ou analíticas.
                nome_depto = row['des_conta']

            # Gravar o valor de nome_depto na nova coluna
            df.at[index, 'centro_custo_bal'] = nome_depto

        # Atualizando a coluna 'centro_custo_bal' com base no dicionário
        # Em 21/02/2025 retirei a funcionalidade de converter o departamento
        # porque no DRG 2.1 na guia CCusto já faz a conversão.
        # df['centro_custo_bal'] = df['centro_custo_bal'].map(
        #     depto_drg).fillna(df['centro_custo_bal'])

        # Filtrar o DataFrame para manter apenas as linhas onde o
        # comprimento de 'Conta' é igual a number_of_char
        df = df[df['conta'].apply(lambda x: len(str(x)) == number_of_char)]

        # Filtrar o DataFrame para manter apenas as linhas onde 'movimento'
        # é diferente de zero
        df = df[df['movimento'] != 0]

        # Remover espaços em branco da coluna 'conta' usando strip()
        df['conta'] = df['conta'].str.strip()

        # Aplicar a função se mes_ext for True
        if m_extenso:
            df = funcger.mes_ext('mes', df)

        # Salvando o dataframe em um novo arquivo Excel
        df.to_excel(arquivo_out,
                    sheet_name='balancetes',
                    index=False, engine='openpyxl')
        check_conversion = True

        # Formatar a guia Balancete
        funcger.format_guia_balancete(df, arquivo_out)

        # Gravar o Resumo
        funcger.criar_resumo(df, arquivo_out)

        # Gravar as propriedades no arquivo
        funcger.record_properties(arquivo_out)

    return (check_conversion, arquivo_out)
