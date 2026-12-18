"""
Gera dados FICTÍCIOS para demonstrar a conciliação de cadastros.

Cria três bases em dados_exemplo/:
  - metas.csv              -> hierarquia comercial com meta do mês (fonte "oficial" de quem está ativo)
  - cadastro_vendedores.csv -> cadastro interno de vendedores (nome correto, cargo, e-mail)
  - sistema_parceiro.csv    -> cadastro no portal de um parceiro, com os problemas comuns do dia a dia:
                               gente que saiu e continua lá, gente que entrou e não foi cadastrada,
                               nomes com prefixo operacional ("SUP 12 ..."), abreviações e erros de digitação.

Nenhum nome, código ou e-mail corresponde a pessoas reais.
"""
import random
from pathlib import Path

import pandas as pd

SEMENTE = 42
PASTA = Path(__file__).parent / "dados_exemplo"

NOMES = ["ANA", "BRUNO", "CARLA", "DIEGO", "EDUARDA", "FELIPE", "GABRIELA", "HUGO", "ISABELA", "JOAO",
         "KARINA", "LUCAS", "MARIANA", "NATAN", "OLIVIA", "PEDRO", "RAFAELA", "SAMUEL", "TATIANE", "VITOR"]
SOBRENOMES = ["ALMEIDA", "BARBOSA", "CARDOSO", "DIAS", "FERREIRA", "GOMES", "LIMA", "MARTINS", "NUNES",
              "OLIVEIRA", "PEREIRA", "RIBEIRO", "SANTOS", "SOUZA", "TEIXEIRA", "VIEIRA"]


def nome_aleatorio(rng):
    return f"{rng.choice(NOMES)} {rng.choice(SOBRENOMES)} {rng.choice(SOBRENOMES)}"


def erro_digitacao(nome, rng):
    """Troca ou remove uma letra (ex.: OLIVEIRA -> OLIVERA)."""
    i = rng.randrange(1, len(nome) - 1)
    if nome[i] == " ":
        return nome
    return nome[:i] + nome[i + 1:] if rng.random() < 0.5 else nome[:i] + nome[i + 1] + nome[i] + nome[i + 2:]


def abreviar(nome):
    """ANA BARBOSA LIMA -> ANA B. LIMA"""
    partes = nome.split()
    if len(partes) < 3:
        return nome
    return " ".join([partes[0]] + [p[0] + "." for p in partes[1:-1]] + [partes[-1]])


def main():
    rng = random.Random(SEMENTE)
    PASTA.mkdir(exist_ok=True)

    # --- Hierarquia: 2 gerentes, 3 supervisores cada, 6 vendedores por supervisor
    pessoas = []  # (codigo, nome, cargo, cod_sup, cod_ger, equipe)
    cod = 100
    for g in range(1, 3):
        cod_ger = str(cod); cod += 1
        pessoas.append((cod_ger, nome_aleatorio(rng), "GERENTE", None, cod_ger, f"GERENCIA {g}"))
        for s in range(1, 4):
            cod_sup = str(cod); cod += 1
            equipe = f"EQUIPE {g}.{s}"
            pessoas.append((cod_sup, nome_aleatorio(rng), "SUPERVISOR", cod_sup, cod_ger, equipe))
            for _ in range(6):
                pessoas.append((str(cod), nome_aleatorio(rng), "VENDEDOR", cod_sup, cod_ger, equipe))
                cod += 1

    vendedores = [p for p in pessoas if p[2] == "VENDEDOR"]

    # metas.csv: só vendedores com meta > 0 contam como ativos. Dois ficam com meta zero (afastados).
    metas = []
    afastados = set(rng.sample([v[0] for v in vendedores], 2))
    for c, _, _, sup, ger, _ in vendedores:
        meta = 0 if c in afastados else rng.randrange(20, 120) * 1000
        metas.append({"cod_vendedor": c, "cod_supervisor": sup, "cod_gerente": ger, "meta_valor": meta})
    # Um código "de sistema" (ex.: venda direta da loja) que deve ser ignorado pela regra de exclusão
    metas.append({"cod_vendedor": "9000", "cod_supervisor": None, "cod_gerente": None, "meta_valor": 50000})
    pd.DataFrame(metas).to_csv(PASTA / "metas.csv", index=False, sep=";")

    # cadastro_vendedores.csv: cadastro interno. Um vendedor com meta está faltando aqui (erro de integração).
    sem_cadastro = rng.choice([v[0] for v in vendedores if v[0] not in afastados])
    cadastro = []
    for c, nome, cargo, _, _, equipe in pessoas:
        if c == sem_cadastro:
            continue
        email = nome.split()[0].lower() + "." + nome.split()[-1].lower() + f"{c}@empresa-exemplo.com"
        cadastro.append({"codigo": c, "nome": nome, "cargo": cargo, "equipe": equipe, "email": email})
    pd.DataFrame(cadastro).to_csv(PASTA / "cadastro_vendedores.csv", index=False, sep=";")

    # sistema_parceiro.csv: o portal externo, desatualizado
    parceiro = []
    ativos = [p for p in pessoas if p[0] not in afastados]
    nao_cadastrados = set(rng.sample([p[0] for p in vendedores if p[0] not in afastados], 3))
    for c, nome, cargo, _, _, _ in ativos:
        if c in nao_cadastrados:
            continue  # entraram há pouco e não foram cadastrados no parceiro
        r = rng.random()
        if cargo == "SUPERVISOR":
            nome_parceiro = f"SUP {c} {nome}"           # prefixo operacional: mesmo nome, não é troca
        elif r < 0.12:
            nome_parceiro = erro_digitacao(nome, rng)   # erro de digitação: mesmo nome
        elif r < 0.22:
            nome_parceiro = abreviar(nome)              # abreviação: mesmo nome
        elif r < 0.30:
            nome_parceiro = nome_aleatorio(rng)          # código reaproveitado por outra pessoa: troca real
        else:
            nome_parceiro = nome
        parceiro.append({"cod_parceiro": c, "colaborador": nome_parceiro})
    # Quem saiu da empresa e continua ativo no parceiro
    for c in list(afastados) + ["777", "778"]:
        parceiro.append({"cod_parceiro": c, "colaborador": nome_aleatorio(rng)})
    pd.DataFrame(parceiro).to_csv(PASTA / "sistema_parceiro.csv", index=False, sep=";")

    print(f"Dados de exemplo gerados em {PASTA}")


if __name__ == "__main__":
    main()
