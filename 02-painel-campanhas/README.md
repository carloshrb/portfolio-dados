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
- **Card para e-mail e WhatsApp:** copia a tabela formatada para colar no e-mail ou gera uma imagem para o WhatsApp.
- **Indicadores:** meta, realizado, % de atingimento, projeção no ritmo atual e prêmio acumulado.
- **Ritmo por dias úteis:** conta só dias úteis da campanha, descontando feriados nacionais fixos e móveis (Carnaval, Sexta-feira Santa e Corpus Christi, calculados a partir da data da Páscoa). Considera as vendas até o dia anterior.
  - Projeção = realizado ÷ dias decorridos × dias totais.
  - Também mostra quanto é preciso vender por dia útil restante para bater a meta.
- **Insights em texto, calculados sem IA:** quantos vendedores já estão em faixa de prêmio, quem está a menos de 10% de subir de faixa e as gerências melhor e pior colocadas.
- **Alertas de conferência:** vendedor sem meta, posição *VAGO* com venda, realizado acima de 3x a meta (provável erro de base) e código de vendedor repetido.
- **Fechamento para o financeiro:** Excel com quem tem prêmio a receber e um resumo por gerência.

## Organização do código

| Arquivo | Papel |
|---|---|
| `metricas.py` | Todas as regras de cálculo, em funções puras e testáveis (calendário, faixas, projeção, alertas, insights) |
| `app.py` | Só a interface em Streamlit |
| `gerar_dados_exemplo.py` | Cria 3 campanhas fictícias com problemas de base colocados de propósito |
| `test_metricas.py` | Testes de feriados, dias úteis, ritmo, faixas e alertas |

## Como rodar

```bash
pip install pandas openpyxl streamlit
python gerar_dados_exemplo.py
streamlit run app.py          # abre em http://localhost:8501
pytest
```

**Entrada:** para cada campanha, em `dados_exemplo/`:

- um CSV (`;`) com `gerencia`, `equipe`, `cod_vendedor`, `vendedor`, `meta` e `realizado`;
- um JSON com a mecânica: período, unidade e faixas de premiação (`minimo_pct` e `premio`).

## Ferramentas

Python, pandas, Streamlit, openpyxl e pytest.
