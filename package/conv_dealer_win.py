import pandas as pd
import sys
from typing import Tuple
from package import funcger

# Função para converter o balancete de Dealernet Windows
# Era utilizado apenas pela Nettai. Usou até o balancete de março/25
# De abril/25 já foi no Dealernet Workflow
# Alterei no cadastro no funcger def dictionary_emp() para a Nettai
# usar o id 2 do Dealernet Workflow


def bal_dealer_windows(arquivo_in: str,
                       arquivo_out: str,
                       current_month: str,
                       current_year: int,
                       number_of_char: int,
                       data_origin: str,
                       character_of_depart: str,
                       conversion_target: int,
                       cod_emp: int,
                       m_extenso: bool) -> Tuple:
    """
    Converte o balancete a partir do arquivo fornecido.

    Parâmetros:
    arquivo (str): O nome do arquivo com o balancete a ser convertido.

    Retorna:
    None: Esta função não retorna nada.
    """
    mens_5: str = ''
    check_conversion = False
    if conversion_target == 1:

        # Em 21/02/2025 retirei a funcionalidade de converter o departamento
        # porque no DRG 2.0 na guia CCusto já faz a conversão.
        # depto_drg = {'VEICULOS NOVOS': 'VEÍCULOS NOVOS',
        #              'VEICULOS USADOS': 'VEÍCULOS SEMINOVOS',
        #              'TESTE DRIVE': 'VEÍCULOS NOVOS',
        #              'PECAS E ACESSORIOS': 'PEÇAS',
        #              'ASSISTENCIA TECNICA': 'ASSISTÊNCIA TÉCNICA',
        #              'MECANICA CUSTO': 'ASSISTÊNCIA TÉCNICA',
        #              'FUNILARIA E PINTURA': 'ASSISTÊNCIA TÉCNICA',
        #              'FUNILARIA CUSTO': 'ASSISTÊNCIA TÉCNICA',
        #              'GARANTIA': 'ASSISTÊNCIA TÉCNICA',
        #              'ADMINISTRACAO': 'ADMINISTRAÇÃO'}

        colunas = ['emp', 'mes', 'ano', 'origem', 'histórico',
                   'centro_custo_bal', 'conta',
                   'des_conta', 'movimento', 'view']

        # extension_type = 2
        # if extension_type == 1:
        #     Caso no nome do arquivo seja YYYY_MM.csv, remover a extensão
        #     extout: str = '_out.xlsx'
        #     arquivo_out = arquivo_in.split('.')[0] + extout

        # Criar um DataFrame vazio
        # df_final = pd.DataFrame()

        # 03/08/24 Passa a verificar se o arquivo existe
        file_arquivo_in_exists = funcger.check_if_file_exists(arquivo_in)
        if file_arquivo_in_exists[0]:
            df = pd.read_excel(arquivo_in, engine='openpyxl')
        else:
            mens_5: str = f'ALERTA:{arquivo_in} não localizado. Conversão cancelada.'
            sys.exit(1)

        # Exclua colunas não nomeadas
        # Não tem colunas não nomeadas no Balancete por Centro de Resultado
        # no Dealernet Windows, mas deixei aqui para lembrar como faz.
        unnamed_collumn = True
        if unnamed_collumn:
            df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

        # Como a Nettai ainda era Dealernet Windows e tem o
        # Balancete por Centro de Resultado nele pode marcar para já sair
        # a Coluna movimento, não precisa criá-la. 25/09/2024
        # Cria a coluna movimento
        criar_coluna_movimento = False
        if criar_coluna_movimento:
            df['movimento'] = df['Débitos'] - df['Créditos']

        # Criar colunas
        df['mes'] = current_month
        df['ano'] = current_year
        df['origem'] = data_origin
        df['histórico'] = ''
        df['view'] = 'Atual'

        # Identificar o departamento
        df['centro_custo_bal'] = None

        current_n_depto = None

        # Variáveis para o código da empresa
        df['emp'] = cod_emp

        # Percorre o dataframe e pega o nome do departamento na coluna
        # Descrição quando a coluna Conta começar com "C.R." e repete
        # este valor até encontrar outro departamento.
        for index, row in df.iterrows():
            if str(row['Conta']).startswith("C.R."):
                current_n_depto = row['Descrição']

            df.at[index, 'centro_custo_bal'] = current_n_depto

        # Filtrando o DataFrame para preservar apenas as linhas onde a
        # coluna 'Conta' tem exatamente number_of_char caracteres
        df = df[df['Conta'].str.len() == number_of_char]

        # Filtrando linhas onde 'movimento' é diferente de zero
        df = df[df['Movimento'] != 0]

        # Atualizando a coluna 'n_depto' com base no dicionário
        # Em 21/02/2025 retirei a funcionalidade de converter o departamento
        # porque no DRG 2.0 na guia CCusto já faz a conversão.
        # df['centro_custo_bal'] = df[
        #         'centro_custo_bal'].map(
        #         depto_drg).fillna(df['centro_custo_bal'])

        # Renomear colunas para padrão DRG 2.0
        df = df.rename(columns={'Movimento': 'movimento',
                                'Conta': 'conta',
                                'Descrição': 'des_conta'})

        # Removendo as colunas desnecessárias
        df.drop(columns=['Saldo Inicial',
                         'Debitos', 'Creditos',
                         'Saldo Final'], inplace=True)

        # Reordenando as colunas
        df = df.reindex(columns=colunas)

        # Concatenar ao DataFrame final
        # df_final = pd.concat([df_final, df_temp], ignore_index=True)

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
