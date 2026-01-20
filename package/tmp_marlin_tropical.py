# NÃO USAR MAIS ESTE.
# ELE FAZ O MESMO QUE O DA GALLOTTI
# TODAS AS EMPRESAS QUE VÃO UTILIZAR O DEALERNET WORKFLOW VAI USAR
# O DA GALLOTTI
# 18/12/24






import pandas as pd
import re
import sys
from package import record_properties
from package import check_if_file_exists


def conv_bal_marlin_tropical(arquivo_in: str,
                             arquivo_out: str,
                             current_month: int,
                             current_year: int,
                             number_of_char: int,
                             data_origin: str,
                             character_of_depart: str,
                             cost_center: str,
                             conversion_system: int,
                             conversion_target: int,
                             cod_emp: int) -> None:

    if conversion_target == 1:

        # arquivo_in = 'c.xlsx'

        depto_drg = {'VEICULOS NOVOS': 'VEÍCULOS NOVOS',
                     'VD': 'VENDA DIRETA',
                     'VEICULOS USADOS': 'VEÍCULOS SEMINOVOS',
                     'F&I': 'F&I',
                     'PEÇAS E ACESSÓRIOS': 'PEÇAS',
                     'AC': 'ACESSÓRIOS',
                     'ASSISTÊNCIA TÉCNICA': 'ASSISTÊNCIA TÉCNICA',
                     'OFICINA': 'ASSISTÊNCIA TÉCNICA',
                     'ADMINISTRAÇÃO': 'ADMINISTRAÇÃO',
                     'VENDA DIRETA': 'VENDA DIRETA',
                     'F & I - FIN E VEND ADICIONAIS': 'VEÍCULOS NOVOS'}

        colunas = ['emp', 'mes', 'ano', 'origem', 'histórico',
                   'n_depto', 'Conta', 'Descrição', 'Movimento',
                   'view']

        # Carregar o arquivo Excel
        # 03/08/24 Passa a verificar se o arquivo existe
        file_arquivo_in_exists = check_if_file_exists(arquivo_in)
        if file_arquivo_in_exists[0]:
            df = pd.read_excel(arquivo_in, engine='openpyxl')
        else:
            print(f'{arquivo_in} não localizado.')
            print(file_arquivo_in_exists)
            sys.exit(1)

        # Inicializando as novas colunas
        df['c_depto'] = ''
        df['n_depto'] = ''
        df['mes'] = current_month
        df['ano'] = current_year
        df['origem'] = data_origin
        df['histórico'] = ''
        df['view'] = 'Atual'
        # Variáveis para armazenar o último código e nome de departamento
        cod_depto = ''
        nome_depto = ''

        # Variáveis para o código da empresa
        df['emp'] = cod_emp

        # Percorrendo o dataframe
        for index, row in df.iterrows():
            conta = row['Conta']
            if isinstance(conta,
                          str) and conta.startswith(character_of_depart):
                # Extraindo cod_depto e nome_depto
                match = re.match(r'C\.R\. (\d{6})  -  (.+)', conta)
                if match:
                    cod_depto = match.group(1)
                    nome_depto = match.group(2)
            elif isinstance(conta, str) and len(conta) == number_of_char:
                # Atualizando as colunas c_depto e n_depto
                df.at[index, 'c_depto'] = cod_depto
                df.at[index, 'n_depto'] = nome_depto

        # Filtrando as linhas com 'Conta' de comprimento igual a qtde_caracter
        df = df[df['Conta'].apply(
            lambda x: isinstance(x, str) and len(x) == number_of_char)]

        # Criando a coluna 'movimento'
        df['Movimento'] = df['Débitos'] - df['Créditos']

        # Removendo as colunas desnecessárias
        df.drop(columns=['Saldo Anterior',
                         'Débitos', 'Créditos',
                         'Saldo Atual', 'c_depto'], inplace=True)

        # Filtrando linhas onde 'movimento' é diferente de zero
        df = df[df['Movimento'] != 0]

        # Atualizando a coluna 'n_depto' com base no dicionário
        df['n_depto'] = df['n_depto'].map(depto_drg).fillna(df['n_depto'])

        # Reordenando as colunas
        df = df.reindex(columns=colunas)

        # Salvando o dataframe em um novo arquivo Excel
        df.to_excel(
            arquivo_out, sheet_name='balancetes',
            index=False, engine='openpyxl')

    # Gravar as propriedades no arquivo
    record_properties(arquivo_out)
