"""
Gera arquivos FICTÍCIOS no mesmo formato das bases reais, para os dois scripts de conciliação rodarem.

dados_exemplo/industria_a/
    BI/BI_hierarquia.xlsx                     aba "Planilha com todos" (hierarquia + meta)
    Banco de Vendedores/Banco Vendedores.xlsx cadastro interno (CPF, e-mail, gerência, equipe)
    Site Industria A/Usuarios_portal.xlsx     o que está cadastrado no portal da indústria
dados_exemplo/industria_b/
    BI/BI_hierarquia.xlsx                     abas "Planilha com todos" e "Plan1"
    Relatorio Promotor/Colaboradores.xlsx     promotores e coordenadores de merchandising
    Dados do site/Relatório de usuários moderador.xlsx

Os arquivos imitam o que vem dos sistemas: linhas de título antes do cabeçalho, códigos como texto ou número,
prefixos operacionais nos nomes ("SUP", "VAGO", "ALAG.A04"), gente que saiu e continua no portal, etc.
Os CPFs são gerados com dígito verificador INVÁLIDO, para nunca coincidirem com um CPF real.
"""
import random
from pathlib import Path

import pandas as pd

SEMENTE = 2026
BASE = Path(__file__).parent / "dados_exemplo"

NOMES = ["ANA", "BRUNO", "CARLA", "DIEGO", "EDUARDA", "FELIPE", "GABRIELA", "HUGO", "ISABELA", "JOAO",
         "KARINA", "LUCAS", "MARIANA", "NATAN", "OLIVIA", "PEDRO", "RAFAELA", "SAMUEL", "TATIANE", "VITOR"]
SOBRENOMES = ["ALMEIDA", "BARBOSA", "CARDOSO", "DIAS", "FERREIRA", "GOMES", "LIMA", "MARTINS", "NUNES",
              "OLIVEIRA", "PEREIRA", "RIBEIRO", "SANTOS", "SOUZA", "TEIXEIRA", "VIEIRA"]


def cpf_ficticio(rng):
    """11 dígitos com o 1º dígito verificador propositalmente errado (CPF inválido)."""
    base = [rng.randint(0, 9) for _ in range(9)]
    soma = sum(d * p for d, p in zip(base, range(10, 1, -1)))
    dv1 = (soma * 10 % 11) % 10
    errado = (dv1 + 1 + rng.randint(0, 7)) % 10
    return "".join(map(str, base + [errado, rng.randint(0, 9)]))


def mascarar(cpf):
    return f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}"


def nome(rng):
    return f"{rng.choice(NOMES)} {rng.choice(SOBRENOMES)} {rng.choice(SOBRENOMES)}"


def com_titulo(df, titulo, linhas_titulo=2):
    """Coloca linhas de título acima do cabeçalho, como nos relatórios exportados dos sistemas."""
    topo = pd.DataFrame([[titulo] + [None] * (df.shape[1] - 1)] + [[None] * df.shape[1]] * (linhas_titulo - 1))
    corpo = pd.DataFrame([df.columns.tolist()] + df.values.tolist())
    return pd.concat([topo, corpo], ignore_index=True)


def salvar(caminho, abas, titulo=True):
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(caminho, engine="openpyxl") as w:
        for aba, df in abas.items():
            saida = com_titulo(df, f"Relatório {aba}") if titulo else df
            saida.to_excel(w, sheet_name=aba, index=False, header=not titulo)


def montar_hierarquia(rng, gerencias):
    """Lista de pessoas: gerentes, supervisores e vendedores, com códigos, CPF e meta."""
    pessoas, cod = [], 300
    for ger_nome, equipes in gerencias.items():
        cod_ger = str(cod); cod += 1
        pessoas.append(dict(cod=cod_ger, nome=nome(rng), cat="GERENTE", ger=ger_nome, eq="", sup=None, cod_ger=cod_ger))
        for eq in equipes:
            cod_sup = str(cod); cod += 1
            pessoas.append(dict(cod=cod_sup, nome=nome(rng), cat="SUPERVISOR", ger=ger_nome, eq=eq, sup=cod_sup, cod_ger=cod_ger))
            for i in range(rng.randint(4, 6)):
                pessoas.append(dict(cod=str(cod), nome=nome(rng), cat="VENDEDOR", ger=ger_nome, eq=eq, sup=cod_sup, cod_ger=cod_ger))
                cod += 1
    for p in pessoas:
        p["cpf"] = cpf_ficticio(rng)
        p["meta"] = rng.randrange(20, 120) * 1000 if p["cat"] == "VENDEDOR" else 0
    vend = [p for p in pessoas if p["cat"] == "VENDEDOR"]
    for p in rng.sample(vend, 2):  # afastados: sem meta no mês
        p["meta"] = 0
    return pessoas


def planilha_com_todos(pessoas):
    linhas = []
    for p in pessoas:
        if p["cat"] != "VENDEDOR":
            continue
        linhas.append({"Gerência": p["ger"], "Equipe": p["eq"], "Código Vendedor": p["cod"], "Cod Gerente": p["cod_ger"],
                       "Sup Código": p["sup"], "Vendedor": p["nome"], "Categoria": "VENDEDOR",
                       "Meta Fabricante Valor": p["meta"]})
    linhas.append({"Gerência": "ALIM GER CAPITAL", "Equipe": "LOJA", "Código Vendedor": "9000", "Cod Gerente": None,
                   "Sup Código": None, "Vendedor": "VENDA DIRETA LOJA", "Categoria": "VENDEDOR",
                   "Meta Fabricante Valor": 50000})  # código de sistema, que a lista de bloqueio ignora
    return pd.DataFrame(linhas)


def banco(pessoas, sem_cadastro=()):
    linhas = []
    for p in pessoas:
        if p["cod"] in sem_cadastro:
            continue
        prefixo = {"GERENTE": "GER", "SUPERVISOR": "SUP"}.get(p["cat"], "")
        linhas.append({"CodVend": int(p["cod"]) if p["cod"].isdigit() else p["cod"],  # às vezes vem como número
                       "Vend": f"{prefixo} {p['nome']}".strip(), "CPF": int(p["cpf"]), "Categ": p["cat"],
                       "E_mail": f"{p['nome'].split()[0].lower()}.{p['cod']}@distribuidora-exemplo.com",
                       "Gerencia": p["ger"], "Equipe": p["eq"]})
    return pd.DataFrame(linhas)


def erro_digitacao(texto, rng):
    i = rng.randrange(1, len(texto) - 2)
    return texto[:i] + texto[i + 1] + texto[i] + texto[i + 2:]


# ---------------------------------------------------------------------------
# Industria A: BI + Banco + portal (conciliacao_industria_a.py)
# ---------------------------------------------------------------------------
def industria_a(rng):
    pasta = BASE / "industria_a"
    pessoas = montar_hierarquia(rng, {"ALIM GER CAPITAL": ["ALIM CAPITAL 1", "ALIM CAPITAL 2"],
                                      "ALIM GER SUL": ["ALIM SUL 1"]})
    vend = [p for p in pessoas if p["cat"] == "VENDEDOR" and p["meta"] > 0]
    sem_cadastro = {rng.choice(vend)["cod"]}  # tem meta no BI e não está no Banco: erro de integração
    salvar(pasta / "BI" / "BI_hierarquia.xlsx", {"Planilha com todos": planilha_com_todos(pessoas)})
    salvar(pasta / "Banco de Vendedores" / "Banco Vendedores.xlsx", {"Plan1": banco(pessoas, sem_cadastro)})

    portal, fora = [], set(p["cod"] for p in rng.sample(vend, 2))  # entraram e não foram cadastrados
    for p in pessoas:
        if p["meta"] == 0 and p["cat"] == "VENDEDOR":
            continue
        if p["cod"] in fora or p["cod"] in sem_cadastro:
            continue
        r = rng.random()
        if p["cat"] == "SUPERVISOR":
            n = f"SUP {p['cod']} {p['nome']}"          # prefixo operacional: mesma pessoa
        elif r < 0.12:
            n = erro_digitacao(p["nome"], rng)          # erro de digitação: mesma pessoa
        elif r < 0.20:
            n = nome(rng)                                # código reaproveitado: troca de nome real
        else:
            n = p["nome"]
        portal.append({"COD_PORTAL": p["cod"], "Colaborador": n})
    for p in [p for p in pessoas if p["cat"] == "VENDEDOR" and p["meta"] == 0] + [{"cod": "777"}, {"cod": "9001"}]:
        portal.append({"COD_PORTAL": p["cod"], "Colaborador": nome(rng)})  # saíram e continuam no portal
    salvar(pasta / "Site Industria A" / "Usuarios_portal.xlsx", {"Usuarios": pd.DataFrame(portal)})


# ---------------------------------------------------------------------------
# Industria B: BI (2 abas) + relatório de promotores + export do portal (hierarquia_industria_b.py)
# ---------------------------------------------------------------------------
def industria_b(rng):
    pasta = BASE / "industria_b"
    pessoas = montar_hierarquia(rng, {"ALIM GER CAPITAL": ["ALIM CAPITAL 1", "ALIM CAPITAL 2"],
                                      "ALIM GER SUL": ["ALIM SUL 1", "ALIM SUL SERRA"],
                                      "ALIM GER LAGOS": ["ALIM LAGOS 1", "ALIM LAGOS 2"],
                                      "ALIM GER NORTE": ["ALIM NORTE 1"]})  # gerência sem aba: vira inconsistência
    hier = planilha_com_todos(pessoas)
    plan1 = banco(pessoas)
    plan1 = pd.concat([plan1, plan1.iloc[[3]]])  # código repetido no Banco
    salvar(pasta / "BI" / "BI_hierarquia.xlsx", {"Planilha com todos": hier, "Plan1": plan1})

    # Relatório de promotores: "(PREFIXO) NOME", coordenadores com prefixo SUPERVISOR
    colab = []
    for regiao in ["DIST ALIM", "SUL", "SERRA LAGOS", "OUTRA REGIAO"]:
        coord = nome(rng)
        colab.append({"Colaborador": f"(SUPERVISOR) {coord}", "Supervisor": "", "CPF": mascarar(cpf_ficticio(rng)), "Status": "Ativo"})
        for _ in range(rng.randint(2, 4)):
            colab.append({"Colaborador": f"({regiao}) {nome(rng)}", "Supervisor": f"(SUPERVISOR) {coord}",
                          "CPF": mascarar(cpf_ficticio(rng)), "Status": rng.choice(["Ativo"] * 5 + ["Inativo"])})
    salvar(pasta / "Relatorio Promotor" / "Colaboradores.xlsx", {"Colaboradores": pd.DataFrame(colab)})

    # Export do portal: parte cadastrada, alguns inativos, pendentes e com perfil diferente
    perfis = {"VENDEDOR": "Vendedor Bronze", "SUPERVISOR": "Supervisor", "GERENTE": "Gerente"}
    site = []
    for p in pessoas:
        r = rng.random()
        if r < 0.15:
            continue  # não cadastrado
        status = "Inativo" if r < 0.22 else ("Cadastro Pendente" if r < 0.27 else "Ativo")
        perfil = perfis[p["cat"]] if rng.random() > 0.05 else "Promotor"
        site.append({"CPF / CNPJ": mascarar(p["cpf"]), "Nome": p["nome"], "Perfil": perfil, "Status": status,
                     "Revenda": "DISTRIBUIDORA EXEMPLO"})
    salvar(pasta / "Dados do site" / "Relatório de usuários moderador.xlsx", {"Usuarios": pd.DataFrame(site)})


def main():
    rng = random.Random(SEMENTE)
    industria_a(rng)
    industria_b(rng)
    print(f"Arquivos de exemplo gerados em {BASE}")


if __name__ == "__main__":
    main()
