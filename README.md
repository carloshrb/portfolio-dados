# Portfólio de Dados e Automação

Códigos em Python que eu uso no trabalho numa distribuidora (vendas, trade marketing e logística), em **versão de portfólio**: a lógica, as regras e a estrutura são as originais. Mudaram só nomes de empresas, indústrias, pessoas e equipes (fictícios), caminhos de pasta e credenciais. Cada projeto tem um gerador de **dados fictícios** no mesmo formato das bases reais, para tudo rodar fora da empresa. Os robôs que entravam em portais de terceiros ficaram de fora.

| Projeto | Para que serve | Técnicas |
|---|---|---|
| [01 · Conciliação de cadastros](01-conciliacao-cadastros/) | Manter a hierarquia de vendedores igual entre a distribuidora e os portais das indústrias, e gerar o arquivo de importação | pandas, similaridade de nomes, regras de hierarquia, Excel |
| [02 · Portal de Campanhas](02-portal-campanhas/) | Acompanhar todas as campanhas de incentivo num lugar só: KPIs, insights, e-mails, PDF/PPT e fechamento | Streamlit, pandas, dias úteis e projeção, IA (Gemini) para ler regras, fpdf2, python-pptx |
| [03 · Rastreio de displays](03-rastreio-displays/) | Apontar displays faturados que ainda não têm foto de instalação no ponto de venda | de-para automático com siglas, regras de desempate, Excel formatado |
| [04 · Conversor Padre](04-conversor-padre/) | Converter e comprimir arquivos até caberem no limite de 20 MB do e-mail | busca binária, PyMuPDF, Tkinter, PyInstaller |

**▶️ Demo ao vivo do Portal de Campanhas:** https://henrique-rosa-campanhas.streamlit.app/ (dados fictícios, sem instalar nada)

![Portal de Campanhas](02-portal-campanhas/imagens/todas_campanhas.png)

## Como rodar

```bash
git clone https://github.com/carloshrb/portfolio-dados.git
cd portfolio-dados
pip install -r requirements.txt
```

Em cada pasta: `python gerar_dados_exemplo.py` e depois o script principal, como descrito no README do projeto. Algumas funções usam o Windows (Outlook, Office, fechar planilhas abertas no Excel); fora dele, o resto funciona normalmente.

## Ferramentas

Python · pandas · Streamlit · Gemini API · openpyxl · xlsxwriter · fpdf2 · python-pptx · PyMuPDF · Pillow · Tkinter

## Contato

Henrique Rosa Belo · [LinkedIn](https://www.linkedin.com/in/henrique-rosa-9b3823165)
