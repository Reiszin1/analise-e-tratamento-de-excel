import pandas as pd
from pathlib import Path


# Importar a base de dados
BASE_DIR = Path(__file__).resolve().parent
INPUTS = BASE_DIR / 'inputs'
OUTPUTS = BASE_DIR / 'outputs'
INPUTS.mkdir(exist_ok=True)
OUTPUTS.mkdir(exist_ok=True)

ARQ = INPUTS / 'Vendas.xlsx'
if not ARQ.exists():
    raise FileNotFoundError(f'Arquivo não encontrado: {ARQ}')

tabela_vendas = pd.read_excel(ARQ)
print('-' * 50)

# Visualizar a base de dados
pd.set_option('display.max_columns', None)
print(tabela_vendas)
print('-' * 50)

# Criar faturamento por loja
print('-' * 16, ' F A T U R A M E N T O ', '-' * 16)
faturamento = tabela_vendas[['ID Loja', 'Valor Final']].groupby('ID Loja').sum()
print(faturamento)
print('-' * 50)

# Criar quantidade de produtos vendididos por loja
print('-' * 16, ' Q U A N T I D A D E ', '-' * 16)
quantidade_produtos = tabela_vendas[['ID Loja', 'Quantidade']].groupby('ID Loja').sum()
print(quantidade_produtos)
print('-' * 50)

# Criar ticket médio por produto em cada loja
print('-' * 16, ' T I C K E T ', '-' * 16)
ticket_medio = (faturamento['Valor Final'] / quantidade_produtos ['Quantidade']).to_frame()
ticket_medio = ticket_medio.rename(columns={0: 'Ticket Médio'})
print(ticket_medio)

# Criar arquivos csv
faturamento.to_csv(OUTPUTS / 'Faturamento.csv', sep=';', encoding='latin1')
quantidade_produtos.to_csv(OUTPUTS / 'Quantidade_Produtos.csv', sep=';', encoding='latin1')
ticket_medio.to_csv(OUTPUTS / 'Ticket_Medio.csv', sep=';', encoding='latin1')

# Enviar um Email com o relaório e arquivos csv
try:
    import win32com.client as win32

    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    mail.To = 'contactreis44@gmail.com'
    mail.Subject = 'Relatório de Vendas por Loja'
    mail.HTMLBody = f'''
    <p>Prezados,</p>
    <p>Segue o relatório de vendas por loja.</p>

    <p>Faturamento:</p>
    {faturamento.to_html(formatters={'Valor Final': 'R${:,.2f}'.format})}

    <p>Quantidade de Produtos Vendidos:</p>
    {quantidade_produtos.to_html}

    <p>Ticket Médio dos Produtos Vendidos:</p>
    {ticket_medio.to_html}

    <p>Arquivos CSV em anexo.</p>

    <p>Qualquer dúvida estou à disposição.</p>
    <p>Atenciosamente,</p>
    <p>Tiago Reis</p>
    ''' 

    # anexa os CSVs
    mail.Attachments.Add(str(OUTPUTS / "faturamento.csv"))
    mail.Attachments.Add(str(OUTPUTS / "quantidade_produtos.csv"))
    mail.Attachments.Add(str(OUTPUTS / "ticket_medio.csv"))
    
    mail.send()

except ImportError:
    print("pywin32 não está instalado neste ambiente. Pulei o envio por e-mail.")
except Exception as e:
    print(f"Falha ao enviar e-mail via Outlook: {e}")