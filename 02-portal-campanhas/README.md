# Portal de Campanhas – Trade

Aplicação web em Streamlit que reúne **todas as campanhas de incentivo** da distribuidora num lugar só: KPIs de todas as indústrias de uma vez, o detalhe de cada campanha, insights calculados, alertas de conferência, e-mails por gerência, apresentação em PDF/PPT e o fechamento para o financeiro.

> **Versão de portfólio do portal que uso no trabalho.** O código, as regras e as telas são os originais. Mudaram só os nomes de indústrias, da empresa, de gerências e de pessoas (fictícios), os caminhos de pasta e a chave de IA, que saiu do código. As planilhas de exemplo são geradas por `gerar_dados_exemplo.py`, no mesmo formato das reais.
>
> O projeto foi idealizado por mim, e todas as decisões de funcionamento são minhas; boa parte do código foi escrita com apoio de IA.

**▶️ Demo ao vivo:** https://henrique-rosa-campanhas.streamlit.app/

![Todas as campanhas](imagens/todas_campanhas.png)

## Por que existe

Montar a apresentação para cada gerência tomava horas: eram várias campanhas, cada uma numa planilha de Excel diferente, sem padrão e difíceis de comparar. A ideia inicial era juntar tudo e deixar a apresentação pronta em poucos cliques. Quando vi o que dava para fazer com pandas, o projeto cresceu.

## O que tem

**📊 Todas as campanhas**
- Cards com quantas campanhas bateram a meta, estão no ritmo, abaixo do ritmo ou sem meta identificada. Os cards funcionam como filtro rápido.
- Panorama da campanha mais atrasada para a mais adiantada, com realizado/meta, projeção, quantos já bateram a meta individual, gatilho da distribuidora, dias úteis restantes e situação.
- Destaques de todas as campanhas, por gerência.

**Página de cada campanha**
- Cabeçalho com etiquetas: situação, vigência e dias úteis restantes, gatilho da distribuidora, regra de premiação e data da planilha.
- **Mecânica:** mostra a arte da campanha (aba *Mecânica* da planilha) e, com IA, lê as regras a partir dela.
- **Insights calculados sem IA:** resultado da empresa, ritmo em dias úteis (com feriados nacionais e do RJ), projeção, quanto falta por dia útil, por gerência e por equipe, quem está perto de bater a meta e o que falta para o gatilho coletivo liberar os prêmios.
- **Visões por nível:** Trade, Gerente, Supervisor e Vendedor, com filtros em cascata.
- Tabela de resultados (AgGrid) com linha de TOTAL e alertas de conferência da base.
- **Card para e-mail e WhatsApp**, na cor da marca: copia como tabela editável ou como imagem.

![Campanha](imagens/campanha.png)

**📧 Disparo de e-mails** pelo Outlook, personalizados por cargo (gerente, supervisor ou vendedor), com os insights de cada um.

**📤 Exportar PDF / PPT:** caderno consolidado por gerência, com capa e uma página por campanha.

**📥 Fechamento para o financeiro:** Excel no modelo de fechamento de campanha, com prêmio mínimo, quadro por gerência e quebra de página para impressão.

**⚙️ Configuração das campanhas**
- Quem recebe cada campanha: gerências e equipes.
- Insight: quais colunas são meta e realizado, quando a detecção automática não acerta.
- Tabela e anexo: colunas que aparecem e se valores zerados ficam ocultos.
- Calendário e premiação: vigência e dias sem expediente.
- Regra: faixas, valor por unidade e gatilho mínimo.
- "Copiar de outra campanha" e "Sugestão automática", que aprende com as escolhas anteriores.

![Configuração](imagens/configuracao.png)

## Como a IA é usada (e onde não é)

- **Na ⚙️:** lê a arte da mecânica e sugere a regra e os parâmetros. A sugestão aparece marcada como *sugestão da IA, não confirmada* até alguém salvar.
- **No e-mail de gerentes e supervisores (opcional):** a IA só **redige** os insights a partir dos fatos já calculados. Se a resposta trouxer um número que não está nesses fatos, ela é descartada e vai o texto padrão.
- **Gemini pela API REST**, com fila de modelos (se um falha ou está sem cota, tenta o próximo). Também aceita OpenAI ou Claude.
- **Gasta pouco:** cada arte é lida uma vez (cache por hash da imagem), o texto de e-mail com os mesmos dados reaproveita a resposta anterior, as imagens são reduzidas antes do envio e o portal guarda os tokens usados em cada chamada. No uso real, cada leitura de mecânica gasta cerca de 3.900 tokens. Roda na cota gratuita do Gemini.
- **Os números do painel nunca vêm da IA:** insights, projeções e prêmios são calculados com pandas.
- Também há um modo que salva o prompt para responder com o Claude manualmente, sem gastar API.

A chave fica na variável de ambiente `GEMINI_API_KEY`. Sem ela, o portal funciona normalmente, só sem a leitura por IA.

## Como rodar

```bash
pip install streamlit pandas openpyxl requests jinja2 fpdf2 python-pptx pillow streamlit-aggrid holidays
python gerar_dados_exemplo.py
streamlit run app_campanhas.py        # ou Iniciar_Portal.bat no Windows, que abre para a rede interna
```

O disparo de e-mails usa o Outlook pelo pywin32, então só funciona no Windows.

**Entradas** (em `dados_exemplo/`; dá para trocar pelas variáveis `PORTAL_PASTA_CAMPANHAS` e `PORTAL_BANCO_VENDEDORES`):
- `Arquivos Base/Banco Vendedores.xlsx`: gerência, equipe, código, nome, categoria e e-mail de cada vendedor.
- `Campanhas Trade - mês atual/*.xlsx`: uma planilha por campanha, com a aba **ACOMP** (o portal acha sozinho o cabeçalho e quais colunas são meta e realizado), a aba **Mecânica** (imagem da arte) e, se houver gatilho coletivo, a aba **Meta Distribuidora**.

Configurações, caches e histórico ficam em `%APPDATA%\PortalCampanhasTrade`.

## Ferramentas

Python, pandas, Streamlit, streamlit-aggrid, API do Gemini (REST), Jinja2, fpdf2, python-pptx, Pillow, openpyxl, holidays e pywin32 (Outlook).
