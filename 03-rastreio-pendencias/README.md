# Rastreio de displays sem foto de instalação

Cruza o que foi faturado de displays (expositores de ponto de venda) com as fotos de instalação registradas pela equipe de merchandising e mostra, por vendedor e por cliente, o que ainda está pendente.

> Projeto recriado do zero com **dados fictícios**, a partir de um problema real que resolvi no trabalho. Nenhum dado, nome de empresa ou regra interna foi reaproveitado.

## O problema

Todo display faturado para um cliente precisa ser fotografado instalado na loja. Só que o sistema de faturamento e o aplicativo de fotos não conversam, e cada um escreve o produto de um jeito:

| No faturamento | No app de fotos |
|---|---|
| DISPLAY ARAMADO CHOCOLATES 5 BANDEJAS | DY ARM CHOCOLATE 5B |
| DISPLAY POLIONDAS DIA DAS CRIANCAS | DY POLI DDC |
| DISPLAY GANCHEIRA PIRULITOS 2026 | GANCHO PIRULITO |

Sem um de-para, nenhum cruzamento direto funciona.

## O que o script faz

1. **Separa o que não precisa de foto** (brindes, flyers, materiais pequenos) por regra de prefixo. Esses itens vão para uma aba própria, para ninguém cobrar à toa.
2. **Monta o de-para sozinho:**
   - normaliza o texto (maiúsculas, sem acento);
   - expande siglas nos dois sentidos (`ARM ↔ ARAMADO`, `DDC ↔ DIA DAS CRIANCAS`);
   - descarta palavras genéricas (`DISPLAY`, `DY`, anos);
   - mede quantas palavras do nome curto aparecem no nome longo, com tolerância a plural e pequenas diferenças (`CHOCOLATE ~ CHOCOLATES`);
   - marca o resultado como *Automático*, *Ambíguo, conferir* ou *Sem correspondência*.
3. **Aplica uma data de corte** às fotos, para não contar instalação de campanha antiga.
4. **Cruza cliente a cliente:** unidades faturadas contra unidades fotografadas.
5. **Atribui cada pendência ao vendedor** responsável pelo cliente, usando a carteira.
6. **Gera um Excel** com as abas Resumo por vendedor, Faltantes, Sem pendências, Foto sem faturamento, Não considerados e De-para produtos.

## Resultado com os dados de exemplo

Os seis produtos casaram automaticamente, com compatibilidade entre 94% e 100%:

```
      vendedor  displays_faturados  displays_com_foto  displays_faltando  cobertura_pct
    BRUNO DIAS                  31                 23                  8           74.2
 EDUARDA GOMES                  38                 30                  8           78.9
   DIEGO SOUZA                  27                 21                  6           77.8
      ANA LIMA                  25                 20                  5           80.0
FELIPE MARTINS                  19                 14                  5           73.7
   CARLA NUNES                   7                  5                  2           71.4
```

A aba **Foto sem faturamento** também aponta três fotos de displays que não foram faturados para aquele cliente, o que pode indicar display remanejado ou foto lançada no cliente errado.

## Como rodar

```bash
pip install pandas openpyxl
python gerar_dados_exemplo.py
python rastreio.py                                   # gera rastreio_displays.xlsx
python rastreio.py --corte 2026-06-01 --limiar 0.85
pytest
```

**Entrada** (CSV separado por `;`, em `dados_exemplo/`):

- `faturamento.csv`: `cod_cliente`, `pedido`, `data`, `produto`, `quantidade`
- `fotos_instalacao.csv`: `cod_cliente`, `data_foto`, `material`
- `clientes.csv`: `cod_cliente`, `nome_cliente`, `cod_vendedor`, `vendedor`, `equipe`

## Ferramentas

Python, pandas, difflib, unicodedata, openpyxl (formatação do Excel) e pytest.
