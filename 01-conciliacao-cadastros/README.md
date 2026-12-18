# Conciliação de cadastros entre bases

Compara três bases de vendedores e diz exatamente o que precisa mudar no portal de um parceiro: quem adicionar, quem remover, quem teve o nome trocado e o que é só diferença de digitação.

> Projeto recriado do zero com **dados fictícios**, a partir de um problema real que resolvi no trabalho. Nenhum dado, nome de empresa ou regra interna foi reaproveitado.

## O problema

Uma distribuidora mantém o cadastro dos vendedores no sistema interno, mas também precisa manter o mesmo cadastro no portal de cada indústria parceira. Com entradas, saídas e trocas de equipe todo mês, os dois ficam diferentes. Conferir isso à mão é demorado e fácil de errar, porque o mesmo nome aparece escrito de jeitos diferentes:

| No sistema interno | No portal do parceiro | É a mesma pessoa? |
|---|---|---|
| MARIANA SANTOS TEIXEIRA | MARIANA S. TEIXEIRA | Sim (abreviação) |
| HUGO MARTINS FERREIRA | SUP 101 HUGO MARTINS FERREIRA | Sim (prefixo do sistema) |
| LUCAS MARTINS FERREIRA | LUCAS MARTINS FERRIERA | Sim (erro de digitação) |
| DIEGO ALMEIDA NUNES | CARLA PEREIRA ALMEIDA | Não (código reaproveitado) |

## O que o script faz

1. **Lê três bases:** metas do mês (quem está ativo e a hierarquia), cadastro interno e cadastro no parceiro.
2. **Define quem está ativo:** vendedor com meta maior que zero, mais o supervisor e o gerente dele. Códigos de sistema que não são pessoas ficam numa lista de exclusão.
3. **Cruza pelo código** e separa:
   - **Adicionar no parceiro:** ativo na empresa e ausente no portal.
   - **Remover do parceiro:** está no portal, mas não tem meta no mês.
   - **Erros de integração:** tem meta, mas não existe no cadastro interno. Esse vai para correção do nosso lado e não é removido do parceiro.
4. **Compara os nomes** quando o código bate e o nome não:
   - remove prefixos operacionais (`SUP 101`, `VAGO` etc.) e acentos;
   - calcula a similaridade de duas formas, letra a letra (`difflib`) e palavra a palavra aceitando abreviações, e fica com a maior;
   - abaixo do limiar (padrão 80%): **Alterar nome**. Acima: **Conferir (mesmo nome)**, para validação rápida.
5. **Gera um Excel** com uma aba por ação e um resumo.

## Resultado com os dados de exemplo

```
                 Ação  Quantidade
Adicionar no parceiro           3
  Remover do parceiro           4
         Alterar nome           3
Conferir (mesmo nome)          13
  Erros de integração           1
```

Das 16 diferenças de nome, só 3 eram trocas de verdade. Sem a etapa de similaridade, as outras 13 virariam alterações desnecessárias no portal.

## Como rodar

```bash
pip install pandas openpyxl
python gerar_dados_exemplo.py      # cria dados_exemplo/ com bases fictícias
python conciliacao.py              # gera conciliacao_resultado.xlsx
python conciliacao.py --limiar 0.85 --pasta outra_pasta --saida resultado.xlsx
pytest                             # testes das regras de limpeza e similaridade
```

**Entrada** (CSV separado por `;`, em `dados_exemplo/`):

- `metas.csv`: `cod_vendedor`, `cod_supervisor`, `cod_gerente`, `meta_valor`
- `cadastro_vendedores.csv`: `codigo`, `nome`, `cargo`, `equipe`, `email`
- `sistema_parceiro.csv`: `cod_parceiro`, `colaborador`

**Saída:** `conciliacao_resultado.xlsx`, com as abas Resumo, Adicionar no parceiro, Remover do parceiro, Alterar nome, Conferir (mesmo nome) e Erros de integração.

## Ferramentas

Python, pandas, difflib (similaridade de textos), openpyxl e pytest.
