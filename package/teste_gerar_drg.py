import pandas as pd
import glob
import sys
import os

sys.stdout.reconfigure(encoding='utf-8')

# Lista de arquivos CSV na pasta
# Certifique-se de estar no diretório certo ou forneça o caminho correto
arquivos_csv = glob.glob('*.csv')

# Criar um DataFrame vazio
df_final = pd.DataFrame()

# Iterar sobre os arquivos CSV e concatenar ao DataFrame final
for arquivo in arquivos_csv:
    print(arquivo)
    # Leia o arquivo CSV usando ponto e vírgula como separador e
    # ISO-8859-1 como encoding
    df_temp = pd.read_csv(arquivo, sep=';', encoding='ISO-8859-1',
                          decimal=',')

    # Adicione uma coluna 'arquivo' com o nome do arquivo
    df_temp['arquivo'] = arquivo

    # Caso no nome do arquivo seja YYYY_MM.csv, remover a extensão
    ano_mes = os.path.splitext(arquivo)[0]
    ano, mes = ano_mes.split('_')
    df_temp['ano'] = ano
    df_temp['mes'] = mes

    # Exclua colunas não nomeadas
    df_temp = df_temp.loc[:, ~df_temp.columns.str.contains('^Unnamed')]

    # Concatenar ao DataFrame final
    df_final = pd.concat([df_final, df_temp], ignore_index=True)

# Salvar o DataFrame final em um arquivo Excel usando openpyxl
df_final.to_excel('balancetes.xlsx', sheet_name='balancetes',
                  index=False, engine='openpyxl')
