import pandas as pd
import sys

sys.stdout.reconfigure(encoding='utf-8')

arquivo_in = 'RCO001_RazaoContabil_CentroResultado_Jan_a_Maio_output.xlsx'

df = pd.read_excel(arquivo_in, sheet_name='razao', engine='openpyxl')

# Filtrar e salvar o filtro em uma variável
contas = ['3.1.1.001.000002', '3.1.1.001.000005']
filt = (
    (df['departamento'] == 'VEICULOS NOVOS')
    & (df['emp'] == 1)
    # & (df['crédito'] < 400_000)
    & (df['débito'] < 1000)
    # & (df['conta'].isin(contas))
    # & (df['histórico'].str.contains('ICMS', na=False))
    & (df['conta'].str.startswith('3.4.3.'))
    & (df['conta'].str.endswith('000003'))
    )

# Aplicar o filtro salvo na variável
# Estes dois comandos executam a mesma coisa
mostrar_estes_prints = False
if mostrar_estes_prints:
    print(df[filt])
    print(df.loc[filt])

# Mas assim pega somente o que solicitar
print(df.loc[filt, ['emp', 'conta', 'débito']])
# Se colocar o til é a negativa
motrar_negativa = False
if motrar_negativa:
    print(df.loc[~filt, 'histórico'])
