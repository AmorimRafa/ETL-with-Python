import pandas as pd
import os
import glob

folder_path = 'src\\data\\raw\\'
excel_files = glob.glob(os.path.join(folder_path, '*.xlsx'))
if not excel_files :
    print("Nenhum arquivo excel encontrado")
else:   

    dfs = []
    for file in excel_files:
        try:
            #le o arquivo
            df_temp = pd.read_excel(file)

            #le somente o nome do arquivo
            file_name = os.path.basename(file)
            df_temp['file_name'] = file_name
            
            if 'brasil' in file_name.lower():
                df_temp['Location'] = 'br'
            elif 'france' in file_name.lower():
                df_temp['Location'] = 'fr'
            elif 'italian' in file_name.lower():
                df_temp['Location'] = 'it'
            else:
                print("pais nao padronizado")

            #cria a coluna "campaign" utilizando regex para extrair somente o nome apos o sinal de igual 
            df_temp['Campaign'] = df_temp['utm_link'].str.extract(r'utm_campaign=(.*)')

            #agrupa o vetor ao dataFrame Dfs
            dfs.append(df_temp)
            

        except Exception as e:
            print(f"erro ao ler o arquivo {file} : {e}")    

if dfs:
    #concatenatodas as tabelas em uma so
    result = pd.concat(dfs, ignore_index=True)

    #cria uma variavel como caminho de saida e cria o arquivo tratado na pasta "ready"
    output_file = os.path.join('src', 'data', 'ready', 'clean.xlsx')

    #escreve os dados nessa variavel output
    writer = pd.ExcelWriter(output_file, engine='xlsxwriter')

    #transforma a tabela concatenada em Excel
    result.to_excel(writer, index=False)  

    #salva o arquivo Excel

    writer._save()
else:
    print("nenhum dado para ser salvo")    


