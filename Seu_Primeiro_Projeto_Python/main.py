
# Passo 4: Abrir o arquivo e analisá-lo calculando os indicadores
# Passo 5: Enviar o resultado em email

import pyautogui as py
import openpyxl
import pandas as pd
import time as tm
import pyperclip as pyp

py.PAUSE = 1
link_drive = 'https://drive.google.com/drive/u/0/folders/1C0uhUfhIIQzl4-V7ekynR5SAKNRSyGJk'
link_gmail = 'https://mail.google.com/mail/u/0/#inbox'
dest_email = 'eduardopaulantt007@gmail.com'
assunto_email = 'Relatório diário de Vendas'

# Passo 1: Entrar no sistema da empresa (link do drive)
py.press('win')
py.write('edge')
py.press('enter')
tm.sleep(2)
py.write(link_drive)
py.press('enter')
tm.sleep(8)
# Passo 2: Exportar a planilha
py.click(x=499, y=507)
py.click(x=606, y=203)
tm.sleep(5)

caminho_arq = r'C:\Users\setor\Downloads\Vendas - Dez.xlsx'
arquivo = pd.read_excel(caminho_arq)

faturamento = arquivo["Valor Final"]. sum()
qntde_prod = arquivo["Quantidade"].sum()
cont_email = f''' 
Segue o relatório diário de vendas do dia de ontem

Faturamento:R${faturamento:,.2f}
Quantidade de produtos vendidos:{qntde_prod:,}
'''

tm.sleep(10)
py.hotkey('ctrl', 't')
py.write(link_gmail)
py.press('enter')
tm.sleep(5)
py.click(x=116, y=172)
tm.sleep(5)
pyp.copy(dest_email)
py.hotkey('ctrl', 'v')
py.press('tab')
pyp.copy(assunto_email)
py.hotkey('ctrl', 'v')
py.press('tab')
pyp.copy(cont_email)
py.hotkey('ctrl', 'v')
py.click(x=821, y=722)
print('Email enviado')