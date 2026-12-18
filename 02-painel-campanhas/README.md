# Painel de acompanhamento de campanhas de incentivo

Painel em Streamlit para acompanhar campanhas de vendas com premiação: atingimento da meta, projeção no ritmo de dias úteis, faixas de prêmio, alertas de conferência da base e fechamento pronto para o financeiro.

> Projeto recriado do zero com **dados fictícios**, a partir de um portal que desenvolvi no trabalho. Esta é uma versão enxuta: nenhum dado, nome de empresa ou regra interna foi reaproveitado.

**Visão geral de todas as campanhas**

![Todas as campanhas](imagens/todas.png)

**Página de uma campanha**

![Campanha](imagens/campanha.png)

![Resultados](imagens/resultados.png)

## O problema

Uma distribuidora roda várias campanhas de incentivo por mês, cada uma com meta por vendedor e faixas de premiação. O acompanhamento era feito abrindo planilhas uma a uma, e as perguntas eram sempre as mesmas: *vamos bater a meta? quem está perto de ganhar? quanto vamos pagar? a base está certa?*

## O que o painel mostra

- **Todas as campanhas de uma vez:** cards com quantas estão batidas, no ritmo, em atenção ou fora do ritmo, e um panorama ordenado da mais atrasada para a mais adiantada. Clicando no nome, abre a campanha.
- **Página de cada campanha:** cabeçalho com etiquetas de situação, vigência e regra; cartão de progresso com o marcador de onde a campanha deveria estar hoje; tabela de resultados na cor da marca, com linha de TOTAL.
- **Filtros em cascata:** gerência, equipe e vendedor. O texto muda para a visão Trade, da gerência, da equipe ou individual.
- **Exportação em PDF e PowerPoint** por gerência, e **tela de configuração** das campanhas (detalhes abaixo).
- **Card para e-mail e WhatsApp:** copia a tabela formatada para colar no e-mail ou gera uma imagem para o WhatsApp.
- **Indicadores:** meta, realizado, % de atingimento, projeção no ritmo atual e prêmio acumulado.
- **Ritmo por dias úteis:** conta só dias úteis da campanha, descontando feriados nacionais fixos e móveis (Carnaval, Sexta-feira Santa e Corpus Christi, calculados a partir da data da Páscoa). Considera as vendas até o dia anterior.
  - Projeção = realizado ÷ dias decorridos × dias totais.
  - Também mostra quanto é preciso vender por dia útil restante para bater a meta.
- **Leitura da mecânica por IA (opcional):** o Gemini lê a arte da campanha e sugere as faixas de premiação (detalhes abaixo).
- **Insights em texto, calculados sem IA:** quantos vendedores já estão em faixa de prêmio, quem está a menos de 10% de subir de faixa e as gerências melhor e pior colocadas.
- **Alertas de conferência:** vendedor sem meta, posição *VAGO* com venda, realizado acima de 3x a meta (provável erro de base) e código de vendedor repetido.
- **Fechamento para o financeiro:** Excel com quem tem prêmio a receber e um resumo por gerência.

## Leitura da mecânica com IA (Gemini)

Cada campanha chega com uma arte, que é a imagem do regulamento. Em vez de alguém digitar as faixas de premiação, o painel manda a arte para o Gemini e recebe as regras em JSON: faixas, critérios, período e um grau de confiança. O resultado aparece como **sugestão**. As faixas só passam a valer quando a pessoa clica em **"Usar estas faixas"**, e a etiqueta do cabeçalho muda para *Regra: lida pela IA ✓ confirmada*.

![Leitura da mecânica](imagens/mecanica_ia.png)

**Por que gasta poucos tokens e roda na cota gratuita:**

| Decisão | Efeito |
|---|---|
| Cache por hash da imagem + versão do prompt | Cada arte é lida **uma vez**. Abrir a campanha de novo não chama a API. |
| Imagem reduzida para no máximo 1600 px, em JPEG 85, antes do envio | Menos tokens de entrada por imagem. |
| Resposta em JSON com campos e tamanhos definidos, `maxOutputTokens` = 1024 | Saída curta e previsível. |
| Modelo da família *flash-lite* e temperatura 0,2 | O modelo mais leve, com respostas estáveis. |
| A IA só lê a regra | Insights, projeções e prêmios são calculados com pandas, sem IA. |

O painel mostra quantos tokens cada leitura gastou, a partir do `usageMetadata` que a própria API devolve.

**Estimativa por leitura** (pela regra da documentação do Gemini; o número real aparece no painel depois da primeira leitura):

| Parte | Como se calcula | Tokens (aprox.) |
|---|---|---|
| Imagem da arte (1200 × 800 px) | Imagens acima de 384 px viram blocos de 768 × 768, cada um com 258 tokens: 2 × 2 blocos | ~1.030 |
| Texto do prompt | ~930 caracteres | ~270 |
| Resposta em JSON | ~500 caracteres | ~150 |
| **Total** | **uma vez por arte, depois sai do cache** | **~1.450** |

Com 20 campanhas novas por mês, por exemplo, seriam cerca de 30 mil tokens no mês inteiro. Há relatos de que a contagem real das imagens pode ficar acima da regra da documentação, então vale conferir o número que o painel mostra.

**Segurança da resposta:** nada da IA entra sem validação. `normalizar()` converte "R$ 250,00" em 250.0, corrige faixas que vêm como fração (0.8 → 80%), troca valores desconhecidos por padrões seguros e limita o tamanho dos textos. Os testes simulam a API, sem gastar tokens.

**Para ativar** (opcional; sem a chave o painel funciona normalmente com as faixas do arquivo):

```bash
# chave gratuita em https://aistudio.google.com/apikey
export GEMINI_API_KEY="sua-chave"        # Windows (PowerShell): $env:GEMINI_API_KEY="sua-chave"
export GEMINI_MODEL="nome-do-modelo"     # opcional; sem isso, usa o primeiro modelo flash-lite disponível
streamlit run app.py
```

## Configuração das campanhas (⚙️)

![Configuração](imagens/configuracao.png)

Tela para ajustar cada campanha sem editar planilha nem código: vigência, unidade, cor da marca, **gerências participantes** (quem fica de fora não entra na tabela, no TOTAL, nos insights nem no fechamento) e **faixas de premiação**. Na aba **📅 Calendário geral**, cadastram-se os dias sem expediente (feriados locais, inventário), e o ritmo de todas as campanhas é recalculado. Os ajustes ficam em `.config/campanhas.json` e têm prioridade sobre o arquivo da campanha. A etiqueta do cabeçalho mostra de onde veio a regra: *do arquivo*, *ajustada na ⚙️* ou *lida pela IA ✓ confirmada*.

## Exportação em PDF e PowerPoint

Foi daqui que o projeto nasceu. A apresentação para as gerências era montada à mão, juntando várias campanhas de planilhas diferentes, e isso tomava muito tempo. No botão **📤 Exportar PDF / PPT**, escolhem-se a gerência e as campanhas, e o caderno sai pronto: uma capa e um slide por campanha, na cor da marca, com indicadores, insights e a tabela dos vendedores daquela gerência. Tabelas longas continuam no slide seguinte.

## Organização do código

| Arquivo | Papel |
|---|---|
| `configuracao.py` | Leitura e gravação dos ajustes da tela ⚙️ e do calendário de dias sem expediente |
| `exportar.py` | Geração do caderno em PDF (fpdf2) e PowerPoint (python-pptx) |
| `ia_mecanica.py` | Leitura da arte pela IA: preparo da imagem, chamada à API REST do Gemini, validação e cache |
| `metricas.py` | Todas as regras de cálculo, em funções puras e testáveis (calendário, faixas, projeção, alertas, insights) |
| `app.py` | Só a interface em Streamlit |
| `gerar_dados_exemplo.py` | Cria 3 campanhas fictícias com problemas de base colocados de propósito |
| `test_metricas.py` | Testes de feriados, dias úteis, ritmo, faixas e alertas |
| `test_ia_mecanica.py` | Testes da leitura por IA com a API simulada (redução da imagem, validação, cache) |

## Como rodar

```bash
pip install pandas openpyxl streamlit requests pillow fpdf2 python-pptx
python gerar_dados_exemplo.py
streamlit run app.py          # abre em http://localhost:8501
pytest
```

**Entrada:** para cada campanha, em `dados_exemplo/`:

- um CSV (`;`) com `gerencia`, `equipe`, `cod_vendedor`, `vendedor`, `meta` e `realizado`;
- um JSON com a mecânica: período, unidade e faixas de premiação (`minimo_pct` e `premio`).

## Ferramentas

Python, pandas, Streamlit, API do Gemini (REST), fpdf2, python-pptx, Pillow, openpyxl e pytest.
