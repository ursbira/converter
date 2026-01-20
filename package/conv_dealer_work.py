import pandas as pd
import re
import sys
from typing import Tuple
from package import funcger


def bal_dealer_workflow(arquivo_in: str,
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

        # Em 21/02/2025 retirei a funcionalidade de converter o departamento
        # porque no DRG 2.0 na guia CCusto já faz a conversão.
        # depto_drg = {'VEICULOS NOVOS': 'VEÍCULOS NOVOS',
        #              'VD': 'VENDA DIRETA',
        #              'VEICULOS USADOS': 'VEÍCULOS SEMINOVOS',
        #              'F&I': 'VEÍCULOS NOVOS',
        #              'PEÇAS E ACESSÓRIOS': 'PEÇAS',
        #              'ACESSORIOS': 'PEÇAS',
        #              'AC': 'ACESSÓRIOS',
        #              'ASSISTÊNCIA TÉCNICA': 'ASSISTÊNCIA TÉCNICA',
        #              'SERVIÇOS MECANICOS': 'ASSISTÊNCIA TÉCNICA',
        #              'OFICINA': 'ASSISTÊNCIA TÉCNICA',
        #              'ADMINISTRAÇÃO': 'ADMINISTRAÇÃO',
        #              'VENDA DIRETA': 'LICITAÇÃO'}

        colunas = ['emp', 'mes', 'ano', 'origem', 'histórico',
                   'centro_custo_bal', 'conta',
                   'des_conta', 'movimento', 'view']

        # Verifica se o arquivo existe e carrega o arquivo Excel
        file_e = funcger.check_if_file_exists(arquivo_in)
        if file_e[0]:
            df = pd.read_excel(arquivo_in, engine='openpyxl')
        else:
            mens_5: str = f'ALERTA:{arquivo_in} não localizado. Conversão cancelada.'
            sys.exit(1)

        # Inicializando as novas colunas
        df['c_depto'] = ''
        df['centro_custo_bal'] = ''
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
                # Atualizando as colunas c_depto e centro_custo_bal
                df.at[index, 'c_depto'] = cod_depto
                df.at[index, 'centro_custo_bal'] = nome_depto

        # Filtrando as linhas com 'Conta' de comprimento igual a qtde_caracter
        df = df[df['Conta'].apply(
            lambda x: isinstance(x, str) and len(x) == number_of_char)]

        # Criando a coluna 'movimento'
        df['movimento'] = df['Débitos'] - df['Créditos']

        # Removendo as colunas desnecessárias
        df.drop(columns=['Saldo Anterior',
                         'Débitos', 'Créditos',
                         'Saldo Atual', 'c_depto'], inplace=True)

        # Filtrando linhas onde 'movimento' é diferente de zero
        df = df[df['movimento'] != 0]

        # Atualizando a coluna 'centro_custo_bal' com base no dicionário
        # Em 21/02/2025 retirei a funcionalidade de converter o departamento
        # porque no DRG 2.0 na guia CCusto já faz a conversão.
        # df['centro_custo_bal'] = df['centro_custo_bal'].map(depto_drg).fillna(df['centro_custo_bal'])

        # Renomear colunas para padrão DRG 2.0
        df = df.rename(columns={'Conta': 'conta',
                                'Descrição': 'des_conta'})

        # Reordenando as colunas
        df = df.reindex(columns=colunas)

        # Aplicar a função se mes_ext for True
        if m_extenso:
            df = funcger.mes_ext('mes', df)

        # Salvando o dataframe em um novo arquivo Excel
        df.to_excel(
            arquivo_out, sheet_name='balancetes',
            index=False, engine='openpyxl')
        check_conversion = True

        # Formatar a guia Balancete
        funcger.format_guia_balancete(df, arquivo_out)

        # Gravar o Resumo
        funcger.criar_resumo(df, arquivo_out)

        # Gravar as propriedades no arquivo
        funcger.record_properties(arquivo_out)

    return (check_conversion, arquivo_out)
