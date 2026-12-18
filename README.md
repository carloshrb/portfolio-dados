# Portfólio de Dados e Automação

Projetos em Python que recriam problemas reais que resolvi no trabalho, em uma distribuidora (vendas, trade marketing e logística). Todos usam **dados fictícios** gerados pelos próprios scripts. Nenhum dado, nome de empresa ou regra interna foi reaproveitado.

| Projeto | Problema | Técnicas |
|---|---|---|
| [01 · Conciliação de cadastros](01-conciliacao-cadastros/) | Manter o cadastro de vendedores igual entre o sistema interno e o portal de um parceiro | Cruzamento de bases, limpeza de texto, similaridade de nomes |
| [02 · Painel de campanhas](02-painel-campanhas/) | Acompanhar metas, ritmo e premiação de campanhas de vendas | Streamlit, projeção por dias úteis, leitura de regras com IA (Gemini) |
| [03 · Rastreio de displays](03-rastreio-pendencias/) | Encontrar displays faturados que ainda não têm foto de instalação | De-para automático entre nomes de produto, siglas, cruzamento por cliente |
| [04 · Compressor de PDF](04-compressor-pdf/) | Fazer arquivos grandes caberem no limite de anexo do e-mail (20 MB), sem pagar ferramenta | Busca binária, PyMuPDF, processamento de imagens |

![Painel de campanhas](02-painel-campanhas/imagens/todas.png)

## Como rodar

```bash
git clone https://github.com/carloshrb/portfolio-dados.git
cd portfolio-dados
pip install -r requirements.txt
```

Cada pasta tem um README com o problema, a solução e os comandos. Em geral:

```bash
cd 01-conciliacao-cadastros
python gerar_dados_exemplo.py   # cria os dados fictícios
python conciliacao.py           # roda a análise
pytest                          # roda os testes
```

## Ferramentas

Python · pandas · Streamlit · Gemini API · PyMuPDF · Pillow · openpyxl · pytest

## Contato

Henrique Rosa Belo · [LinkedIn](https://www.linkedin.com/in/henrique-rosa-9b3823165)
