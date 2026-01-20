# -*- coding: utf-8 -*-

from typing import Tuple
from package import executar_instrucoes
from package import ledger_dealernet
from package import ledger_nbs
from package import mapear_ambiente
from package import read_dictionary

# Alterado para compilar para a Autobel dia 28/10/25
print('aaaa')


def main(via_tela: int, file_in: str, year: int,
         month: int, cod_emp: int, report: int, m_extenso: bool) -> Tuple:
    mens_1: str = 'Conversão via janela windows'
    mens_2: str = ''
    mens_3: str = ''
    mens_4: str = ''
    mens_5: str = ''
    confirm_conversion = (False, None)
    # Definir nome do arquivo de log (última alteração: 22/12/2024 22:54)
    CONFIG_ARQ: str = 'configdrg.log'

    # Definir o final do nome do arquivo de saída
    EXT_ARQOUT: str = '_DRG.xlsx'

    # Variáveis do Ambiente e temporárias
    log_criado = mapear_ambiente(CONFIG_ARQ)
    if log_criado[0]:
        mens_5: str = 'Log criado/atualizado.'
    else:
        mens_5: str = log_criado[1]

    # Variável que define se vai converter balancete ou razão
    conversion_target: int = 0   # Somente para inicializar a variável

    # Definições que são fixas para todos os clientes
    data_origin: str = 'Contabilidade'

    # Recebe valores da tela
    if via_tela == 1:
        id_emp: int = cod_emp
        current_month: int = month
        current_year: int = year
        conversion_target: int = report
        trial_balance_file: str = file_in

    else:
        # Informar manualmente quando não recebe por parâmetro ou tela
        id_emp: int = 81
        current_month: int = 10
        current_year: int = 2024
        # 1 = Balancete; 2 = Razão Dealernet; 3 = Razão NBS
        conversion_target: int = 1
        # Arquivo a ser convertido
        # trial_balance_file: str = '2024_10_Gallotti_REC.xlsx'  # (53)
        trial_balance_file: str = '_2024_10_Autobel.xlsx'     # (81)

    # Localizar o cliente
    cad_cli = read_dictionary(id_emp,
                              current_year, current_month, EXT_ARQOUT)
    mens_4 = cad_cli[9]
    if conversion_target == 1:
        if cad_cli[7]:
            confirm_conversion = executar_instrucoes(int(cad_cli[5]),
                                                     cad_cli[6], id_emp,
                                                     trial_balance_file,
                                                     cad_cli[8],
                                                     conversion_target,
                                                     current_month,
                                                     current_year,
                                                     data_origin, m_extenso)
            mens_2: str = confirm_conversion[1]
        else:
            mens_3: str = f'[Alerta]: Cliente {cad_cli[2]} identificado, más chave {cad_cli[5]} inválida!'
    else:
        match conversion_target:
            case 2:
                # Este formato por enquando apenas para o Dealernet
                tipo_arquivo = '.csv'
                # nome_arquivo = '2024_09_Razão'
                nome_arquivo = 'final'
                char_dem = ';'
                arquivo_csv_atual = nome_arquivo + tipo_arquivo
                arquivo_csv_output = nome_arquivo + '_output' + tipo_arquivo
                ledger_dealernet.conv_razao_dealernet(arquivo_csv_atual,
                                                      arquivo_csv_output,
                                                      char_dem)
            case 3:
                # Formato para o Razão CSV do NBS
                # Os testes foram feitos com os arquivos da Retirauto
                tipo_arquivo = '.csv'
                nome_arquivo = 'Razao_todas'
                char_dem = ';'
                arquivo_in = nome_arquivo + tipo_arquivo
                arquivo_out = nome_arquivo + '_cor' + tipo_arquivo
                sepini = 2
                sepend = 8
                sep_current = ';'
                sepnew = '.'
                ledger_nbs.conv_razao_nbs(arquivo_in, arquivo_out,
                                          sepini, sepend,
                                          sep_current, sepnew)
            case _:
                mens_4: str = f'{conversion_target}: Relatório desconhecido'
    return (confirm_conversion[0], confirm_conversion[1],
            mens_1, mens_2, mens_3, mens_4, mens_5)
