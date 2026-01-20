import pandas as pd
from funcger import record_properties
import uuid


var_uuid = uuid.uuid4()

arquivo_in = 'RCO001_RazaoContabil_CentroResultado_Jan_a_Maio_output.xlsx'
arquivo_out = 'razao_out.xlsx'

just_one_sheet = True

df = pd.DataFrame()

with pd.ExcelFile(arquivo_in) as xls:
    if just_one_sheet:
        df = pd.read_excel(xls, sheet_name='razao', engine='openpyxl')
    else:
        # Iterar sobre todas as planilhas no arquivo
        for sheet_name in xls.sheet_names:
            # Carregar a planilha atual em um DataFrame
            df = pd.read_excel(xls, sheet_name=sheet_name)

df['movimento'] = df['débito'] - df['crédito']
df['id'] = var_uuid
# Salvando o dataframe em um novo arquivo Excel

df.to_excel(
    arquivo_out, sheet_name='razao_out', index=False, engine='openpyxl')

# Montar os Parâmetros para as propriedades no arquivo excel
title = 'Razão Contábil Padrão Bira'
subject = 'Razão Contábil para filtragem rápida'
description = 'Razão Contábil por Centro de Resultado'
keywords = 'razão, contábil, centro, resultado'
category = 'Confidencial - uso interno'

record_properties(arquivo_out, title, subject, description, keywords, category)
