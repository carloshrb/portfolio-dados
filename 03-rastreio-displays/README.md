# Rastreio de displays de merchandising

Cruza os displays faturados para cada cliente com as fotos de instalação registradas no aplicativo da equipe de merchandising, e aponta o que está faltando, por vendedor.

> **Versão de portfólio do código que uso no trabalho.** A lógica e as regras são as originais. Mudaram os nomes de indústria, de equipes e de produtos (fictícios), os caminhos e os dados de entrada, gerados por `gerar_dados_exemplo.py`. O robô (Playwright) que baixava o relatório do aplicativo foi retirado, e o arquivo é lido da pasta `AppFotos`.

## Por que existe

A indústria pede que **todos** os displays entregues sejam registrados com foto. Quando algum fica sem registro, a distribuidora fica mal com ela. Descobrir o que faltava dependia de cruzar dados de vários lugares diferentes. Hoje o rastreio inteiro leva de 1 a 2 minutos.

## Como funciona

1. **Lê o BI** (pedidos faturados), procurando sozinho a aba e a linha de cabeçalho certas, e também a **Base Clientes** (carteira) e a aba **Produtos Industria** (variações de nome do produto e da nota fiscal).
2. **Lê as fotos** do aplicativo, só a partir da data de corte (`DATA_CORTE_APPFOTOS`).
3. **Monta o de-para** entre o nome do produto no faturamento e o nome do material no app, que nunca é igual:
   - normaliza o texto e expande siglas (`ARM ↔ ARAMADO`, `RPG ↔ ROUPAGEM`, `DDC ↔ DIA DAS CRIANÇAS`, `HLW ↔ HALLOWEEN`…);
   - calcula a compatibilidade por cobertura de palavras (75%) e similaridade do texto (25%) e aceita acima de 80%;
   - usa as variações da aba *Produtos Industria* para aumentar as chances;
   - **travas:** Halloween nunca casa com Dia das Crianças, e "dupla face" só casa com "dupla face";
   - aceita de-para manual (`DE_PARA_MANUAL`) quando a regra não resolve.
4. **Aplica as regras da operação:**
   - a carteira da *Base Clientes* manda no vendedor do cliente; se o CNPJ tem mais de um cadastro, o desempate prefere as **equipes da pasta dedicada** e depois a equipe `A05`;
   - CNPJs com vendedor fixo (`CNPJS_FIXOS`), como as vendas da própria loja;
   - pedidos "guarda-chuva" faturados num cliente e entregues em várias lojas são divididos (`REGRAS_PEDIDO`);
   - brindes, flyers e materiais pequenos **não são cobrados** (lista exata e regra por prefixo);
   - marca se o cliente tem promotor no roteiro.
5. **Classifica cada pedido:** *Escaneado*, *Faltante*, *Faltante (Captura Anterior ao Pedido)*, *Faltante (Material Divergente)* ou *Não considerado*. Fotos em clientes sem pedido também aparecem.
6. **Gera** `Acompanhamento Displays Industria B Merchan.xlsx` com as abas Resumo Faltantes, Sem Pendências, Não considerados, Resumo por Vendedor (com % escaneado), De-Para Produtos, BI e AppFotos. O Excel sai formatado, com cabeçalho colorido, status por cor e filtros.

## Como rodar

```bash
pip install pandas numpy openpyxl
python gerar_dados_exemplo.py
python rastreio_displays.py
```

## Ferramentas

Python, pandas, numpy, difflib, unicodedata e openpyxl (formatação). No Windows, também usa pywin32 para fechar planilhas abertas antes de gravar.
