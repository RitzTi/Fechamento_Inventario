import pandas as pd
import os
import pyautogui
import time
from openpyxl import load_workbook
import openpyxl
from tkinter import Tk
import re

pyautogui.alert('O script foi iniciado!')
pyautogui.PAUSE = 0.5

# Carregue o arquivo Excel existente com o Pandas
nome_do_arquivo = r'C:\TEMP\testelogistica\Posição_estoque.xlsx'
linha_cabecalho = 9
df = pd.read_excel(nome_do_arquivo, header=linha_cabecalho)

# Crie um novo DataFrame contendo os dados a partir da linha 10
novo_df = df.iloc[9:]  # Comece a partir da 10ª linha em diante

# Selecione apenas as colunas desejadas
colunas_selecionadas = df[["COD.ITEM", "Descricao ", "UN", "Tipo", "Outubro/2023", "Máx", "R$ Var", "% Var", "Custo"]]

# Nomeie a nova planilha
novo_nome_planilha = 'Tratamento_Posicao_Estoque'

# Use o Pandas para criar uma nova planilha em um novo arquivo Excel
with pd.ExcelWriter('Novo_Posicao_estoque.xlsx', engine='openpyxl') as writer:
    colunas_selecionadas.to_excel(writer, sheet_name=novo_nome_planilha, index=False)

# Salve os dados no formato de valor (removendo as fórmulas)
novo_arquivo = openpyxl.load_workbook('Novo_Posicao_estoque.xlsx')
novo_planilha = novo_arquivo[novo_nome_planilha]

for row in novo_planilha.iter_rows(min_row=2, max_row=novo_planilha.max_row, min_col=5, max_col=9):
    for cell in row:
        if cell.data_type == 'f':
            cell.data_type = 'n'

novo_arquivo.save(r'C:\TEMP\testelogistica\Novo_Posicao_estoque.xlsx')

print(f'Uma nova planilha "{novo_nome_planilha}" foi criada com sucesso no arquivo Excel contendo apenas as colunas desejadas no formato de valor.')

# Abra os arquivos Excel
arquivo_origem = openpyxl.load_workbook(r'C:\TEMP\testelogistica\Novo_Posicao_estoque.xlsx')
arquivo_destino = openpyxl.load_workbook(r'C:\TEMP\testelogistica\10 - Indicadores de inventario OUT 23.xlsx')

# Acesse as planilhas desejadas
planilha_origem = arquivo_origem.active  # ou selecione a planilha específica
planilha_destino = arquivo_destino['Valor estoque']  # ou selecione a planilha específica

# Inicie a linha de origem na linha 2
linha_origem = 2

# Inicie a linha de destino na linha 11
linha_destino = 11

# Copie os dados da planilha de origem para a planilha de destino a partir da linha 11
for linha in planilha_origem.iter_rows(min_row=linha_origem, min_col=1, max_col=3):
    for celula_origem in linha:
        celula_destino = planilha_destino.cell(row=linha_destino, column=celula_origem.column)
        celula_destino.value = celula_origem.value
    linha_destino += 1
    linha_origem += 1

# Salve as alterações no arquivo de destino
arquivo_destino.save(r'C:\TEMP\testelogistica\10 - Indicadores de inventario OUT 23.xlsx')

############################# PEGANDO RELATORIO DO LOGIX SUP8710 #####################################

#Abre a pasta do Lgix teste
time.sleep(15)
pyautogui.hotkey('winleft', 'r')
time.sleep(2)
pyautogui.write('\\\BEHFP001\BEH_Share\Shared\Publico\Automacao')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)

#Abre o Logix teste
logix = pyautogui.locateOnScreen('logix2.png', confidence=0.7)
pyautogui.doubleClick(logix)
time.sleep(30)

executar = pyautogui.locateOnScreen('executar.png', confidence=0.7)
pyautogui.click(executar)
time.sleep(45)

pyautogui.hotkey('ctrl', 'f9')
time.sleep(3)
print('apertei f9')
pyautogui.write('SUP8710')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(5)

sup8710 = pyautogui.locateOnScreen('sup8710.png', confidence=0.7)
pyautogui.click(sup8710)
time.sleep(1)
pyautogui.click(button='right')
time.sleep(3)
processo = pyautogui.locateOnScreen('processo.png', confidence=0.7)
pyautogui.click(processo)
time.sleep(20)
pyautogui.hotkey('i')
pyautogui.write('10')
time.sleep(1)
check = pyautogui.locateOnScreen('check.png', confidence=0.7)
pyautogui.doubleClick(check)
time.sleep(5)
pyautogui.hotkey('p')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('ctrl', 'insert')
time.sleep(1)
pyautogui.hotkey('esc')
time.sleep(1650)

pyautogui.hotkey('alt','f4')
time.sleep(2)
pyautogui.hotkey('enter')
time.sleep(2)
pyautogui.hotkey('alt','f4')
time.sleep(5)
finalizar2 = pyautogui.locateOnScreen('finalizar.png', confidence=0.7)
pyautogui.click(finalizar2)
pyautogui.click(finalizar2)
time.sleep(4)

pyautogui.hotkey('winleft', 'r')
time.sleep(2)
pyautogui.write('\\\BEHFP001\lst')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)
pyautogui.hotkey('ctrlleft', 'e')
time.sleep(1)
pyautogui.write('sup8710.brunogpr.lst')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(4)
pyautogui.hotkey('tab')
time.sleep(0.5)
pyautogui.hotkey('down')
pyautogui.hotkey('up')
pyautogui.hotkey('ctrlleft', 'c')
time.sleep(1)
pyautogui.hotkey('winleft', 'r')
time.sleep(2)
pyautogui.write(r'C:\TEMP\testelogistica')
pyautogui.hotkey('enter')
time.sleep(0.5)
pyautogui.hotkey('winleft', 'Up')
time.sleep(1)
pyautogui.hotkey('tab')
time.sleep(0.5)
pyautogui.hotkey('ctrlleft', 'v')
time.sleep(8)
pyautogui.hotkey('f2')
time.sleep(0.5)
pyautogui.hotkey('ctrlleft', 'a')
time.sleep(0.5)
pyautogui.write('sup8710.brunogpr.lst')
time.sleep(0.5)
pyautogui.hotkey('enter')

# ############################### TRATANDO TXT PARA NAO TER MAIS O CABECALHO ###########################################################

time.sleep(10)
# Nome do arquivo de entrada
arquivo_entrada = r'C:\TEMP\testelogistica\sup8710.brunogpr.lst'

# Nome do arquivo de saída
arquivo_saida = r'C:\TEMP\testelogistica\sup8710.lst'

# Número da linha a partir da qual começar a copiar
linha_inicial = 9

# Lista para armazenar as linhas do arquivo de saída
linhas_saida = []

with open(arquivo_entrada, 'r') as entrada:
    linhas = entrada.readlines()

    # Flag para indicar se estamos em uma página válida
    em_pagina = False

    for linha in linhas:
        # Verifica se a linha contém informações relevantes
        if em_pagina:
            linhas_saida.append(linha)

        # Ativa a flag ao encontrar uma linha que indica início de página
        if linha.strip().startswith("COD. ITEM"):
            em_pagina = True
            linhas_saida.append(linha)

        # Desativa a flag ao encontrar uma linha que indica fim de página
        elif linha.strip() == "":
            em_pagina = False

# Escreve as linhas no novo arquivo
with open(arquivo_saida, 'w') as saida:
    saida.writelines(linhas_saida)

print(f'Todas as informações a partir da linha {linha_inicial} de cada página foram copiadas para {arquivo_saida}.')

# Especificar o caminho do arquivo de texto
nome_arquivo_txt = r'C:\TEMP\testelogistica\sup8710.lst'

# Ler o arquivo de texto
dados = pd.read_csv(nome_arquivo_txt, delimiter='\t', encoding='latin1', header=None)

# Filtrar as linhas que começam com número
dados = dados[dados[0].str[0].str.isdigit()]

# Especificar o nome do arquivo Excel de saída
nome_arquivo_excel = r'C:\TEMP\testelogistica\sup8710.xlsx'

# Escrever os dados filtrados no arquivo do Excel
dados.to_excel(nome_arquivo_excel, index=False, header=False)

print(f"Arquivo Excel '{nome_arquivo_excel}' gerado com sucesso.")

# # ######################### TRANSFORMANDO TEXTO EM COLUNA #################################################################

time.sleep(8)
pyautogui.hotkey('winleft', 'r')
time.sleep(2)
pyautogui.write(r'C:\TEMP\testelogistica')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)
pyautogui.hotkey('ctrlleft', 'e')
time.sleep(1)
pyautogui.write('sup8710.xlsx')
time.sleep(2)
pyautogui.hotkey('enter')
time.sleep(2)
pyautogui.hotkey('tab')
time.sleep(1)
pyautogui.hotkey('down')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(8)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)
pyautogui.hotkey('ctrlleft', 'space')
time.sleep(1)
pyautogui.hotkey('alt')
time.sleep(1)
pyautogui.hotkey('s')
time.sleep(1)
pyautogui.hotkey('c')
time.sleep(2)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('alt', 'f4')
time.sleep(1)
pyautogui.hotkey('enter')

# Aguarde até que a planilha seja carregada completamente
time.sleep(5)  # Ajuste conforme necessário

# Carregue o arquivo Excel
excel_path = r'C:\TEMP\testelogistica\sup8710.xlsx'
workbook = openpyxl.load_workbook(excel_path)

# Selecione a planilha desejada
sheet = workbook['Sheet1']

# Ajuste a largura da coluna (por exemplo, coluna A)
sheet.column_dimensions['A'].width = 18
sheet.column_dimensions['B'].width = 25

# Salve as alterações no arquivo Excel
workbook.save(excel_path)


# ######################## COPIAR PARA ABA CURVA ###########################################

time.sleep(8)
# Carregue a planilha de origem
arquivo_original = openpyxl.load_workbook(r'C:\TEMP\testelogistica\sup8710.xlsx')
planilha_original = arquivo_original['Sheet1']

# Leitura dos dados da planilha original a partir da linha 8
dados_originais = []
for linha in planilha_original.iter_rows(min_row=8, values_only=True):
    dados_originais.append(linha)

# Crie um DataFrame Pandas com os dados originais
df = pd.DataFrame(dados_originais, columns=[coluna[0].column_letter for coluna in planilha_original.iter_cols()])

# Carregue a planilha de destino
arquivo_destino = openpyxl.load_workbook(r'C:\TEMP\testelogistica\10 - Indicadores de inventario OUT 23.xlsx')
planilha_destino = arquivo_destino['CURVA ABC']

# Encontre a linha de destino
linha_destino = 8

# Copie os dados do DataFrame para a planilha de destino a partir da linha de destino
for indice, linha in enumerate(df.iterrows()):
    for coluna, valor in zip(df.columns, linha[1]):
        planilha_destino[coluna + str(linha_destino + indice)].value = valor

# Salve as alterações na planilha de destino
arquivo_destino.save(r'C:\TEMP\testelogistica\10 - Indicadores de inventario OUT 23.xlsx')

############################# PEGANDO RELATORIO DO LOGIX SUP50003 #####################################

time.sleep(8)
#Abre a pasta do Logix teste
time.sleep(1)
pyautogui.hotkey('winleft', 'r')
time.sleep(2)
pyautogui.write('\\\BEHFP001\BEH_Share\Shared\Publico\Automacao')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)

#Abre o Logix teste
logix = pyautogui.locateOnScreen('logix2.png', confidence=0.7)
pyautogui.doubleClick(logix)
time.sleep(30)

executar = pyautogui.locateOnScreen('executar.png', confidence=0.7)
pyautogui.click(executar)
time.sleep(45)

pyautogui.hotkey('ctrl', 'f9')
time.sleep(1)
print('apertei f9')
pyautogui.write('SUP50003')
time.sleep(0.5)
pyautogui.hotkey('enter')
time.sleep(25)
pyautogui.hotkey('ctrlleft', 'p')
time.sleep(8)
avancado = pyautogui.locateOnScreen('avancado.png', confidence=0.7)
pyautogui.click(avancado)
time.sleep(2)
pyautogui.hotkey('enter')
pyautogui.write('01/10/2023:31/10/2023')
time.sleep(0.5)
pyautogui.hotkey('enter')
time.sleep(0.5)
pyautogui.hotkey('enter')
time.sleep(0.5)
pyautogui.hotkey('enter')
time.sleep(0.5)
pyautogui.hotkey('enter')
time.sleep(0.5)
pyautogui.hotkey('enter')
time.sleep(0.5)
pyautogui.hotkey('enter')
pyautogui.write('*AIN+|AIN-|INV+|INV-*')
time.sleep(0.5)
pyautogui.hotkey('enter')
pyautogui.hotkey('f10')
relatorio = pyautogui.locateOnScreen('relatorio.png', confidence=0.7)
pyautogui.click(relatorio)
time.sleep(5)
arquivo = pyautogui.locateOnScreen('arquivo.png', confidence=0.7)
pyautogui.click(arquivo)
time.sleep(5)
pyautogui.write('relatoriosup')
time.sleep(2)
paste = pyautogui.locateOnScreen('paste.png', confidence=0.7)
pyautogui.click(paste)
time.sleep(5)
pyautogui.hotkey('tab')
pyautogui.hotkey('tab')
pyautogui.write('c:\Temp\\')
salvar = pyautogui.locateOnScreen('salvar.png', confidence=0.7)
pyautogui.click(salvar)
time.sleep(5)
pyautogui.hotkey('f10')
time.sleep(10)
relatorio1 = pyautogui.locateOnScreen('relatorio.png', confidence=0.7)
pyautogui.click(relatorio1)
time.sleep(8)
pyautogui.hotkey('tab')
pyautogui.hotkey('tab')
pyautogui.hotkey('tab')
pyautogui.hotkey('space')
pyautogui.hotkey('f10')
time.sleep(5)
pyautogui.hotkey('tab')
pyautogui.hotkey('tab')
pyautogui.write('c:\Temp\\')
salvar2 = pyautogui.locateOnScreen('salvar.png', confidence=0.7)
pyautogui.click(salvar2)
time.sleep(5)
pyautogui.hotkey('alt', 'f4')
time.sleep(2)
finalizar = pyautogui.locateOnScreen('finalizar.png', confidence=0.7)
pyautogui.click(finalizar)
pyautogui.click(finalizar)
time.sleep(5)

######################### TRANSFORMANDO RELATORIO SUP50003 EM EXCEL ##################################################

time.sleep(8)
# Defina o número de linhas do cabeçalho em cada página
linhas_cabecalho_por_pagina = 9

# Nome do arquivo original e do novo arquivo
arquivo_original = 'c:\TEMP\\relatoriosup50003.lst'
arquivo_novo = 'c:\TEMP\\sup50003.lst'

# Abre o arquivo original para leitura
with open(arquivo_original, 'r') as f_original:
    # Lê todas as linhas do arquivo original
    linhas = f_original.readlines()

    # Abre o novo arquivo para escrita
    with open(arquivo_novo, 'w') as f_novo:
        # Inicializa a variável para acompanhar o número de linhas do cabeçalho já lidas
        contador_linhas_cabecalho = 0

        # Itera sobre as linhas do arquivo original
        for i, linha in enumerate(linhas):
            # Verifica se a linha começa com uma data no formato "31/10/2023"
            if re.match(r'\d{2}/\d{2}/\d{4}', linha):
                # Se a linha começa com uma data, escreve no novo arquivo
                f_novo.write(linha)
            elif contador_linhas_cabecalho == linhas_cabecalho_por_pagina and i + 1 < len(linhas):
                # Adiciona uma quebra de linha para separar as páginas
                f_novo.write('\n')
                contador_linhas_cabecalho = 0
            else:
                contador_linhas_cabecalho += 1


time.sleep(8)
#Abre a pasta do Logix teste
time.sleep(1)
pyautogui.hotkey('winleft', 'r')
time.sleep(2)
pyautogui.write('c:\TEMP\\')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)
pyautogui.hotkey('ctrlleft', 'e')
time.sleep(2)
pyautogui.write('sup50003.lst')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('tab')
time.sleep(1)
pyautogui.hotkey('down')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('ctrlleft', 'a')
time.sleep(1)
pyautogui.hotkey('ctrlleft', 'c')
time.sleep(1)
pyautogui.hotkey('winleft')
time.sleep(0.5)
pyautogui.write('excel')
time.sleep(0.5)
pyautogui.hotkey('enter')
time.sleep(8)
pyautogui.hotkey('winleft', 'Up')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(2)
pyautogui.hotkey('ctrlleft', 'v')
time.sleep(2)
pyautogui.hotkey('alt')
time.sleep(1)
pyautogui.hotkey('a')
time.sleep(1)
pyautogui.hotkey('s')
time.sleep(1)
procurar =  pyautogui.locateOnScreen('procurar.png', confidence=0.7)
pyautogui.click(procurar)
time.sleep(5)
pyautogui.write(r'C:\TEMP\testelogistica')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(2)
pyautogui.write('relatoriosup50003')
pyautogui.hotkey('enter')
time.sleep(10)
pyautogui.hotkey('alt', 'f4')

# # # ######################### TRANSFORMANDO TEXTO EM COLUNA #################################################################

time.sleep(8)
pyautogui.hotkey('winleft', 'r')
time.sleep(2)
pyautogui.write(r'C:\TEMP\testelogistica')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)
pyautogui.hotkey('ctrlleft', 'e')
time.sleep(1)
pyautogui.write('relatoriosup50003.xlsx')
time.sleep(2)
pyautogui.hotkey('enter')
time.sleep(2)
pyautogui.hotkey('tab')
time.sleep(1)
pyautogui.hotkey('down')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(8)
pyautogui.hotkey('winleft', 'Up')
time.sleep(3)
pyautogui.hotkey('left')
time.sleep(1)
pyautogui.hotkey('ctrlleft', 'space')
time.sleep(1)
pyautogui.hotkey('alt')
time.sleep(1)
pyautogui.hotkey('s')
time.sleep(1)
pyautogui.hotkey('c')
time.sleep(2)
pyautogui.hotkey('enter')
time.sleep(1)
seta = pyautogui.locateOnScreen('seta.png', confidence=0.7)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(0.5)
pyautogui.click(seta)
time.sleep(1)
novalinha = pyautogui.locateOnScreen('novalinha.png', confidence=0.7)
pyautogui.click(novalinha)
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(1)
pyautogui.hotkey('enter')
time.sleep(3)
pyautogui.hotkey('alt', 'f4')
time.sleep(2)
pyautogui.hotkey('enter')

# Aguarde até que a planilha seja carregada completamente
time.sleep(5)  # Ajuste conforme necessário

########################################### TIRANDO ITENS DUPLICADOS POR REV E NOR ##################################################

time.sleep(4)
# Caminho para o arquivo Excel
caminho_arquivo = r'C:\TEMP\testelogistica\relatoriosup50003.xlsx'

# Lê o arquivo Excel em um DataFrame sem nomes de coluna
df = pd.read_excel(caminho_arquivo, header=None)

# Verifica as condições específicas
linhas_duplicadas = df.duplicated(subset=1, keep=False)  # Assumindo que a segunda coluna seja a coluna 1
linhas_valores_opostos = (df.iloc[:, -2] == -df.iloc[:, -2].shift()) & (df.iloc[:, -1] != df.iloc[:, -1].shift())

# Filtra o DataFrame com base nas condições
resultados = df[linhas_duplicadas & linhas_valores_opostos]

# Exibe os resultados
print(resultados)

######################################## COPIANDO DADOS PARA ABA BASE_50003 ###########################################################

# Carregue a planilha de origem
arquivo_original = openpyxl.load_workbook(r'C:\TEMP\testelogistica\relatoriosup50003.xlsx')
planilha_original = arquivo_original['Planilha1']

# Leitura dos dados da planilha original a partir da linha 8
dados_originais = []
for linha in planilha_original.iter_rows(min_row=8, values_only=True):
    dados_originais.append(linha)

# Crie um DataFrame Pandas com os dados originais
df = pd.DataFrame(dados_originais, columns=[coluna[0].column_letter for coluna in planilha_original.iter_cols()])

# Carregue a planilha de destino
arquivo_destino = openpyxl.load_workbook(r'C:\TEMP\testelogistica\10 - Indicadores de inventario OUT 23.xlsx')
planilha_destino = arquivo_destino['BASE_50003']

# Encontre a linha de destino
linha_destino = 8

# Copie os dados do DataFrame para a planilha de destino a partir da linha de destino
for indice, linha in enumerate(df.iterrows()):
    for coluna, valor in zip(df.columns, linha[1]):
        planilha_destino[coluna + str(linha_destino + indice)].value = valor

# Salve as alterações na planilha de destino
arquivo_destino.save(r'C:\TEMP\testelogistica\10 - Indicadores de inventario OUT 23.xlsx')


pyautogui.alert('O script foi finalizado!')
pyautogui.PAUSE = 0.5
