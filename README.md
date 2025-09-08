# Análise e Tratamento de Excel — Relatório por Loja

Script em Python que:

1. Lê `inputs/Vendas.xlsx`;
2. Calcula **Faturamento**, **Quantidade vendida** e **Ticket Médio** por loja;
3. Exporta para `outputs/*.csv`;
4. Envia um e-mail com as tabelas no corpo (HTML) **e** os CSVs anexados (via **Outlook Desktop clássico / pywin32**).

## 📁 Estrutura do projeto

```
.
├─ inputs/
│  └─ Vendas.xlsx
├─ outputs/
│  ├─ Faturamento.csv
│  ├─ Quantidade_Produtos.csv
│  └─ Ticket_Medio.csv
├─ venv/
├─ main.py
└─ README.md
```

---

## ✅ Pré-requisitos

- **Windows + Outlook Desktop (clássico)** configurado (para envio via COM).
- **Python 3.10+** (testado com 3.11).
- Excel com as colunas mínimas: **ID Loja**, **Valor Final**, **Quantidade**.

---

## 🧰 Instalação

### 1) Criar e ativar o *venv*

```powershell
py -3.11 -m venv venv
.env\Scriptsctivate
```

### 2) Instalar dependências

```powershell
python -m pip install --upgrade pip
pip install pandas openpyxl pywin32
python -m pywin32_postinstall -install
```

---

## ▶️ Execução

1. Coloque `Vendas.xlsx` em `inputs/`.
2. Rode:

```powershell
python main.py
```

- Os CSVs serão gerados em `outputs/`.
- O e-mail é montado com **HTML + anexos** e enviado via **Outlook**.

---

## 📊 O que o script calcula

| **Tabela / Arquivo**                | **Uso**            | **Função / Regra**                                                | **Relação**                                             |
|---|---|---|---|
| `tabela_vendas` (origem)            | Base de entrada    | Leitura do Excel (`pandas.read_excel`)                            | Colunas mín.: `ID Loja`, `Valor Final`, `Quantidade`   |
| `faturamento`                       | Agregação por loja | `groupby('ID Loja')['Valor Final'].sum()`                         | Derivada de `tabela_vendas`                            |
| `quantidade_produtos`               | Agregação por loja | `groupby('ID Loja')['Quantidade'].sum()`                          | Derivada de `tabela_vendas`                            |
| `ticket_medio`                      | Métrica por loja   | `(faturamento / quantidade_produtos).rename('Ticket Médio')`      | Combina as duas agregações                             |
| `outputs/Faturamento.csv`           | Exportação         | `to_csv(sep=';', encoding='latin1', index=False)`                 | Conteúdo de `faturamento`                              |
| `outputs/Quantidade_Produtos.csv`   | Exportação         | `to_csv(...)`                                                     | Conteúdo de `quantidade_produtos`                      |
| `outputs/Ticket_Medio.csv`          | Exportação         | `to_csv(...)`                                                     | Conteúdo de `ticket_medio`                             |

---

## ✉️ Envio de e-mail (Outlook clássico / pywin32)

**Ajustes importantes no HTML e anexos:**

```python
# Corpo HTML (observe o uso de to_html() COM parênteses)
mail.HTMLBody = f"""
<p>Prezados,</p>
<p>Segue o relatório de vendas por loja.</p>

<p><b>Faturamento</b></p>
{faturamento.to_html(formatters={{'Valor Final': 'R${{:,.2f}}'.format}}, index=False)}

<p><b>Quantidade de Produtos Vendidos</b></p>
{quantidade_produtos.to_html(index=False)}

<p><b>Ticket Médio</b></p>
{ticket_medio.to_html(index=False)}

<p>Arquivos CSV em anexo.</p>
<p>Atenciosamente,<br>Tiago Reis</p>
"""

# Anexos (use os MESMOS nomes gerados nos CSVs)
mail.Attachments.Add(str(OUTPUTS / "Faturamento.csv"))
mail.Attachments.Add(str(OUTPUTS / "Quantidade_Produtos.csv"))
mail.Attachments.Add(str(OUTPUTS / "Ticket_Medio.csv"))

# Enviar (ou use mail.Display(True) para revisar)
mail.Send()
```

---

## 📄 Referência rápida de comandos

```powershell
# criar venv e ativar
py -3.11 -m venv venv
.env\Scriptsctivate

# dependências
python -m pip install --upgrade pip
pip install pandas openpyxl pywin32
python -m pywin32_postinstall -install

# executar
python main.py
```
