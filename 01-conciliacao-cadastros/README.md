# Conciliação de cadastros com portais de indústrias

Dois scripts que conferem, uma vez por mês, se o cadastro de vendedores no portal de cada indústria parceira está igual ao da distribuidora, e geram o que precisa ser feito no portal: quem adicionar, quem remover, quem trocou de nome e o arquivo pronto para importar.

> **Versão de portfólio do código que uso no trabalho.** A lógica, as regras e a estrutura são as originais. Mudaram só os nomes de empresas, de pessoas e de equipes (fictícios), os caminhos de pasta e os dados de entrada, que são gerados por `gerar_dados_exemplo.py`. Senhas, CPFs e CNPJs reais foram retirados, e o robô que baixava o relatório do portal ficou de fora.

## Por que existe

Antes era tudo manual: pegar a base da distribuidora, pedir a base da indústria (quando ela tinha) ou abrir o portal e conferir **nome por nome**. Demorava, e o erro mais comum era deixar alguém passar. Hoje eu deixo rodando, vou beber água e, quando volto, só preciso enviar.

## `conciliacao_industria_a.py`: hierarquia da Industria A

Confere a hierarquia de vendedores entre o BI, o Banco de Vendedores e o cadastro no portal da indústria.

- **Pasta base:** `dados_exemplo/industria_a`, com as subpastas `BI`, `Banco de Vendedores` e `Site Industria A`. Também aceita outra pasta como argumento.
- **Lê qualquer relatório exportado:** procura sozinho a linha de cabeçalho nas 15 primeiras linhas, porque os sistemas exportam com títulos antes da tabela.
- **Quem vale:** só vendedores com **meta > 0** no BI, mais os supervisores e gerentes deles.
- **Regras:**
  - lista de códigos ignorados (blacklist), para códigos de sistema que não são pessoas;
  - limpeza de prefixos operacionais antes de comparar nomes (`SUP`, `GER`, `VAGO`, códigos como `ACAP.A01`);
  - comparação de nomes por similaridade (`difflib`), com limiar de 80%.
- **Gera** `Att Industria A (<mês>).xlsx` com as abas:
  - *Adicionar no site Industria A*, já com CPF, e-mail, gerência e supervisão para preencher o cadastro;
  - *Remover do site Industria A*;
  - *Alteração de nome*, quando o código é o mesmo mas a pessoa é outra;
  - *Validação – Falsos Positivos*, quando o nome muda só por prefixo ou digitação (similaridade ≥ 80%) e não precisa alterar;
  - *Erros de Integração*, para quem tem meta no BI mas não existe no Banco de Vendedores.

## `hierarquia_industria_b.py`: hierarquia da Industria B

Monta a hierarquia completa no **layout de importação** do portal da indústria, separada por região, e compara com quem já está cadastrado.

- **Entradas:** BI (abas *Planilha com todos* e *Plan1*), relatório de promotores e o relatório de usuários exportado do portal.
- **Regras de negócio:**
  - só vendedores com meta > 0;
  - gerência do BI → aba de saída (`MAPA_GERENCIA`); em algumas abas só entram equipes específicas e outras são sempre excluídas;
  - cada pessoa entra com o **CPF do superior**: vendedor → supervisor → gerente → gerente nacional; promotor → coordenador de merchandising;
  - promotores separados pelo prefixo entre parênteses no nome (`(DIST ALIM) FULANO`), e prefixos desconhecidos são ignorados;
  - CPFs em qualquer formato são padronizados para `000.000.000-00`;
  - se o mesmo CPF aparece duas vezes no portal, vale o cadastro **Ativo**.
- **Gera:**
  - `Atualizacao_hierarquia_Industria_B (<mês>).xlsx`, com uma aba por região, *Inconsistências* (CPF vazio, código repetido, supervisor ausente, CPF em duas regiões…), *Cadastro Site* (quem cadastrar, reativar, aprovar ou corrigir o perfil), *Resumo* e *Fontes*;
  - a pasta `Para subir (<mês>)`, com **um arquivo por região já no layout de importação**.
- **Cuidados de uso:** fecha no Excel só as planilhas da pasta do projeto antes de rodar e, se o arquivo de saída estiver aberto, salva uma cópia com a hora no nome.

## Como rodar

```bash
pip install pandas openpyxl xlsxwriter
python gerar_dados_exemplo.py        # cria dados_exemplo/ no formato das bases reais
python conciliacao_industria_a.py
python hierarquia_industria_b.py
```

Os CPFs gerados têm **dígito verificador inválido de propósito**, para nunca coincidirem com um CPF real.

## Ferramentas

Python, pandas, difflib, regex, openpyxl e xlsxwriter. No Windows, também usa pywin32 para fechar planilhas abertas.
