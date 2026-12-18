"""
Conciliação de cadastros entre três bases.

Pergunta de negócio: o cadastro de vendedores no portal de um parceiro está igual ao da empresa?

Fontes:
  - metas.csv               quem está ativo no mês (tem meta > 0) e a hierarquia (supervisor e gerente)
  - cadastro_vendedores.csv nome correto, cargo, equipe e e-mail
  - sistema_parceiro.csv    o que está cadastrado hoje no portal do parceiro

Saída: um Excel com uma aba por ação a tomar:
  - Adicionar no parceiro   ativos na empresa que não estão no portal
  - Remover do parceiro     estão no portal, mas não estão ativos na empresa
  - Alterar nome            mesmo código, mas a pessoa é outra (código reaproveitado)
  - Conferir (mesmo nome)   nome diferente só por prefixo, abreviação ou erro de digitação
  - Erros de integração     têm meta, mas não existem no cadastro interno
  - Resumo                  contagem por ação

Uso:
    python conciliacao.py                       # usa dados_exemplo/
    python conciliacao.py --pasta minha_pasta --saida resultado.xlsx --limiar 0.8
"""
import argparse
import re
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

# Códigos de sistema que não são pessoas (ex.: venda direta da loja) e devem ser ignorados
CODIGOS_IGNORADOS = {"9000"}

# Tokens que aparecem antes do nome em alguns sistemas e não fazem parte dele
PREFIXOS_OPERACIONAIS = {"SUP", "GER", "VEND", "ATD", "VAGO"}


# ---------------------------------------------------------------------------
# Limpeza
# ---------------------------------------------------------------------------
def limpar_codigo(serie: pd.Series) -> pd.Series:
    """'123.0 ' -> '123'; vazios viram NA."""
    s = serie.astype(str).str.strip().str.upper().str.replace(r"\.0$", "", regex=True)
    return s.replace({"NAN": pd.NA, "NONE": pd.NA, "": pd.NA, "<NA>": pd.NA})


def normalizar_nome(nome) -> str:
    """Maiúsculas, sem acento, sem espaços duplicados."""
    if pd.isna(nome):
        return ""
    s = unicodedata.normalize("NFKD", str(nome).upper())
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip()


def remover_prefixo_operacional(nome) -> str:
    """'SUP 104 MARIANA DIAS' -> 'MARIANA DIAS'. Corta tokens iniciais com número ou da lista de prefixos."""
    tokens = normalizar_nome(nome).split()
    i = 0
    while i < len(tokens) and (any(ch.isdigit() for ch in tokens[i]) or tokens[i] in PREFIXOS_OPERACIONAIS):
        i += 1
    return " ".join(tokens[i:])


# ---------------------------------------------------------------------------
# Similaridade de nomes
# ---------------------------------------------------------------------------
def similaridade_tokens(a: str, b: str) -> float:
    """
    Compara palavra por palavra e aceita abreviação ('B.' casa com 'BARBOSA').
    Resolve o caso 'ANA B. LIMA' x 'ANA BARBOSA LIMA', que a comparação letra a letra marca como diferente.
    """
    ta, tb = a.split(), b.split()
    if not ta or not tb:
        return 0.0
    curto, longo = (ta, tb) if len(ta) <= len(tb) else (tb, ta)
    usados, pontos = set(), 0.0
    for t in curto:
        melhor, idx = 0.0, None
        for j, u in enumerate(longo):
            if j in usados:
                continue
            if t.endswith(".") and u.startswith(t[:-1]):
                s = 1.0
            elif u.endswith(".") and t.startswith(u[:-1]):
                s = 1.0
            else:
                s = SequenceMatcher(None, t, u).ratio()
            if s > melhor:
                melhor, idx = s, j
        if idx is not None:
            usados.add(idx)
        pontos += melhor
    # Penaliza nomes com quantidades de palavras muito diferentes
    return pontos / len(curto) * (len(curto) / len(longo)) ** 0.25


def similaridade(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    return max(SequenceMatcher(None, a, b).ratio(), similaridade_tokens(a, b))


# ---------------------------------------------------------------------------
# Leitura
# ---------------------------------------------------------------------------
def ler_bases(pasta: Path):
    metas = pd.read_csv(pasta / "metas.csv", sep=";", dtype=str)
    cadastro = pd.read_csv(pasta / "cadastro_vendedores.csv", sep=";", dtype=str)
    parceiro = pd.read_csv(pasta / "sistema_parceiro.csv", sep=";", dtype=str)

    for col in ["cod_vendedor", "cod_supervisor", "cod_gerente"]:
        metas[col] = limpar_codigo(metas[col])
    metas["meta_valor"] = pd.to_numeric(metas["meta_valor"], errors="coerce").fillna(0)
    cadastro["codigo"] = limpar_codigo(cadastro["codigo"])
    parceiro["cod_parceiro"] = limpar_codigo(parceiro["cod_parceiro"])

    metas = metas[~metas["cod_vendedor"].isin(CODIGOS_IGNORADOS)]
    cadastro = cadastro[~cadastro["codigo"].isin(CODIGOS_IGNORADOS)]
    parceiro = parceiro[~parceiro["cod_parceiro"].isin(CODIGOS_IGNORADOS)].dropna(subset=["cod_parceiro"])
    return metas, cadastro, parceiro


# ---------------------------------------------------------------------------
# Regras
# ---------------------------------------------------------------------------
def codigos_ativos(metas: pd.DataFrame) -> dict:
    """Ativo = vendedor com meta > 0, mais o supervisor e o gerente dele. Retorna {codigo: papel}."""
    com_meta = metas[metas["meta_valor"] > 0]
    papeis = {}
    for c in com_meta["cod_gerente"].dropna():
        papeis[c] = "Gerente"
    for c in com_meta["cod_supervisor"].dropna():
        papeis[c] = "Supervisor"
    for c in com_meta["cod_vendedor"].dropna():
        papeis[c] = "Vendedor"
    return papeis


def conciliar(metas, cadastro, parceiro, limiar=0.80) -> dict:
    ativos = codigos_ativos(metas)

    # 1) Erros de integração: tem meta, mas não está no cadastro interno
    sem_cadastro = sorted(set(ativos) - set(cadastro["codigo"].dropna()))
    erros = pd.DataFrame({
        "Código": sem_cadastro,
        "Papel": [ativos[c] for c in sem_cadastro],
        "Problema": ["Tem meta no mês, mas não existe no cadastro interno"] * len(sem_cadastro),
    })

    base = cadastro[cadastro["codigo"].isin(ativos)].copy()
    cruz = base.merge(parceiro, left_on="codigo", right_on="cod_parceiro", how="outer", indicator=True)

    # 2) Adicionar: ativo e cadastrado internamente, mas fora do parceiro
    adicionar = cruz[cruz["_merge"] == "left_only"][["codigo", "nome", "cargo", "equipe", "email"]]

    # 3) Remover: no parceiro, mas não ativo. Quem tem meta e só falta no cadastro interno
    #    não é removido: vai para "Erros de integração", porque o problema está do nosso lado.
    so_parceiro = cruz[(cruz["_merge"] == "right_only") & (~cruz["cod_parceiro"].isin(sem_cadastro))]
    remover = so_parceiro[["cod_parceiro", "colaborador"]].copy()
    remover["Motivo"] = "Sem meta no mês (desligado ou afastado)"

    # 4) Mesmo código nos dois lados: o nome bate?
    ambos = cruz[cruz["_merge"] == "both"].copy()
    ambos["nome_empresa"] = ambos["nome"].map(normalizar_nome)
    ambos["nome_parceiro"] = ambos["colaborador"].map(normalizar_nome)
    diferentes = ambos[ambos["nome_empresa"] != ambos["nome_parceiro"]].copy()
    diferentes["nome_parceiro_limpo"] = diferentes["colaborador"].map(remover_prefixo_operacional)
    diferentes["similaridade"] = [
        similaridade(a, b) for a, b in zip(diferentes["nome_empresa"], diferentes["nome_parceiro_limpo"])
    ]

    alterar = diferentes[diferentes["similaridade"] < limiar]
    conferir = diferentes[diferentes["similaridade"] >= limiar]

    colunas_nome = {"codigo": "Código", "colaborador": "Nome no parceiro", "nome": "Nome correto",
                    "cargo": "Cargo", "equipe": "Equipe", "similaridade": "Similaridade"}
    alterar = alterar[["codigo", "colaborador", "nome", "cargo", "equipe", "similaridade"]].rename(columns=colunas_nome)
    conferir = conferir[["codigo", "colaborador", "nome", "cargo", "equipe", "similaridade"]].rename(columns=colunas_nome)

    resultado = {
        "Adicionar no parceiro": adicionar.rename(columns={"codigo": "Código", "nome": "Nome", "cargo": "Cargo",
                                                            "equipe": "Equipe", "email": "E-mail"}),
        "Remover do parceiro": remover.rename(columns={"cod_parceiro": "Código", "colaborador": "Nome no parceiro"}),
        "Alterar nome": alterar,
        "Conferir (mesmo nome)": conferir,
        "Erros de integração": erros,
    }
    resultado["Resumo"] = pd.DataFrame({
        "Ação": list(resultado.keys()),
        "Quantidade": [len(df) for df in resultado.values()],
    })
    return resultado


def exportar(resultado: dict, saida: Path):
    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        ordem = ["Resumo"] + [k for k in resultado if k != "Resumo"]
        for aba in ordem:
            df = resultado[aba].copy()
            if "Similaridade" in df.columns:
                df["Similaridade"] = (df["Similaridade"] * 100).round(1).astype(str) + "%"
            df.to_excel(writer, sheet_name=aba[:31], index=False)
            ws = writer.sheets[aba[:31]]
            for col in ws.columns:
                largura = max(len(str(c.value or "")) for c in col) + 2
                ws.column_dimensions[col[0].column_letter].width = min(largura, 45)


def main():
    pasta_padrao = Path(__file__).parent / "dados_exemplo"
    p = argparse.ArgumentParser(description="Concilia o cadastro de vendedores com o portal de um parceiro.")
    p.add_argument("--pasta", type=Path, default=pasta_padrao, help="pasta com os três CSVs")
    p.add_argument("--saida", type=Path, default=Path("conciliacao_resultado.xlsx"))
    p.add_argument("--limiar", type=float, default=0.80,
                   help="similaridade mínima para considerar que é a mesma pessoa (0 a 1)")
    args = p.parse_args()

    metas, cadastro, parceiro = ler_bases(args.pasta)
    resultado = conciliar(metas, cadastro, parceiro, args.limiar)
    exportar(resultado, args.saida)

    print("Resumo da conciliação:")
    print(resultado["Resumo"].to_string(index=False))
    print(f"\nArquivo gerado: {args.saida}")


if __name__ == "__main__":
    main()
