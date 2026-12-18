"""
Rastreio de displays: o que foi faturado e ainda não tem foto de instalação no ponto de venda.

Fontes:
  - faturamento.csv       pedidos de materiais faturados por cliente
  - fotos_instalacao.csv  fotos registradas no app de merchandising
  - clientes.csv          vendedor e equipe responsáveis por cada cliente

O desafio é que o mesmo produto tem nomes diferentes nos dois sistemas:
    "DISPLAY ARAMADO CHOCOLATES 5 BANDEJAS"  x  "DY ARM CHOCOLATE 5B"
O script monta sozinho um de-para entre os nomes (siglas + similaridade de palavras) e depois
cruza cliente a cliente.

Uso:
    python rastreio.py
    python rastreio.py --pasta minha_pasta --corte 2026-01-01 --limiar 0.8 --saida rastreio.xlsx
"""
import argparse
import re
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

# Siglas usadas no app de fotos <-> termo por extenso no faturamento
SINONIMOS = {
    "ARAMADO": "ARM",
    "ROUPAGEM": "RPG",
    "POLIONDAS": "POLI",
    "DIA DAS CRIANCAS": "DDC",
    "GANCHEIRA": "GANCHO",
    "BANDEJAS": "5B",
}

# Palavras que não ajudam a diferenciar um display de outro
PALAVRAS_IGNORADAS = {"DISPLAY", "DY", "DP", "DE", "DA", "DO", "COM", "C", "UN", "2025", "2026"}

# Itens que não precisam de foto de instalação (brindes, materiais pequenos)
PREFIXOS_NAO_CONSIDERADOS = ["BRINDE", "FLYER", "PCT C/", "CLIP STRIP"]


# ---------------------------------------------------------------------------
# Texto
# ---------------------------------------------------------------------------
def normalizar(texto) -> str:
    if pd.isna(texto):
        return ""
    s = unicodedata.normalize("NFKD", str(texto).upper())
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^A-Z0-9/\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def expandir_sinonimos(texto: str) -> str:
    """Acrescenta a sigla quando aparece o termo e vice-versa, para os dois lados ficarem comparáveis."""
    extra = []
    for termo, sigla in SINONIMOS.items():
        if termo in texto:
            extra.append(sigla)
        if re.search(rf"\b{re.escape(sigla)}\b", texto):
            extra.append(termo)
    return " ".join([texto] + extra)


def tokens(texto: str) -> set[str]:
    return {t for t in expandir_sinonimos(normalizar(texto)).split() if t not in PALAVRAS_IGNORADAS and len(t) > 1}


def motivo_nao_considerado(produto) -> str | None:
    p = normalizar(produto)
    for prefixo in PREFIXOS_NAO_CONSIDERADOS:
        if p.startswith(normalizar(prefixo)):
            return f"Não exige foto (regra: começa com '{prefixo}')"
    return None


# ---------------------------------------------------------------------------
# De-para automático entre nomes de produto
# ---------------------------------------------------------------------------
def compatibilidade(produto: str, material: str) -> float:
    """
    Fração das palavras do material (nome curto, do app) que aparecem no produto (nome longo, do faturamento).
    Cada palavra casa com a mais parecida do outro lado (CHOCOLATE ~ CHOCOLATES).
    """
    tp, tm = tokens(produto), tokens(material)
    if not tp or not tm:
        return 0.0
    soma = sum(max(SequenceMatcher(None, m, p).ratio() for p in tp) for m in tm)
    return soma / len(tm)


def montar_de_para(produtos, materiais, limiar=0.8) -> pd.DataFrame:
    linhas = []
    for prod in sorted(set(produtos)):
        notas = sorted(((compatibilidade(prod, mat), mat) for mat in set(materiais)), reverse=True)
        melhor, mat = notas[0] if notas else (0.0, None)
        segundo = notas[1][0] if len(notas) > 1 else 0.0
        if melhor < limiar:
            status = "Sem correspondência"
        elif melhor - segundo < 0.05:
            status = "Ambíguo, conferir"
        else:
            status = "Automático"
        linhas.append({"produto_faturamento": prod, "material_app": mat if melhor >= limiar else None,
                       "compatibilidade": round(melhor * 100, 1), "status": status})
    return pd.DataFrame(linhas)


# ---------------------------------------------------------------------------
# Cruzamento
# ---------------------------------------------------------------------------
def rastrear(fat: pd.DataFrame, fotos: pd.DataFrame, clientes: pd.DataFrame, corte: str, limiar: float) -> dict:
    fat = fat.copy()
    fat["motivo"] = fat["produto"].map(motivo_nao_considerado)
    nao_considerados = fat[fat["motivo"].notna()].drop(columns=[])
    fat = fat[fat["motivo"].isna()].drop(columns="motivo")

    fotos = fotos[pd.to_datetime(fotos["data_foto"]) >= pd.Timestamp(corte)].copy()

    de_para = montar_de_para(fat["produto"], fotos["material"], limiar)
    mapa = dict(zip(de_para["material_app"], de_para["produto_faturamento"]))
    mapa.pop(None, None)
    fotos["produto"] = fotos["material"].map(mapa)

    faturado = fat.groupby(["cod_cliente", "produto"], as_index=False).agg(
        faturado=("quantidade", "sum"), pedidos=("pedido", lambda s: ", ".join(map(str, sorted(set(s))))),
        ultimo_faturamento=("data", "max"))
    fotografado = fotos.dropna(subset=["produto"]).groupby(["cod_cliente", "produto"], as_index=False).agg(
        fotografado=("material", "size"), ultima_foto=("data_foto", "max"))

    cruz = faturado.merge(fotografado, on=["cod_cliente", "produto"], how="outer", indicator=True)
    cruz[["faturado", "fotografado"]] = cruz[["faturado", "fotografado"]].fillna(0).astype(int)
    cruz["faltam"] = (cruz["faturado"] - cruz["fotografado"]).clip(lower=0)
    cruz = cruz.merge(clientes, on="cod_cliente", how="left")

    colunas = ["equipe", "vendedor", "cod_cliente", "nome_cliente", "produto", "pedidos", "ultimo_faturamento",
               "faturado", "fotografado", "faltam", "ultima_foto"]
    com_fat = cruz[cruz["_merge"] != "right_only"]
    faltantes = com_fat[com_fat["faltam"] > 0][colunas].sort_values(["equipe", "vendedor", "nome_cliente"])
    ok = com_fat[com_fat["faltam"] == 0][colunas].sort_values(["equipe", "vendedor", "nome_cliente"])
    sem_faturamento = cruz[cruz["_merge"] == "right_only"][["equipe", "vendedor", "cod_cliente", "nome_cliente",
                                                            "produto", "fotografado", "ultima_foto"]]

    resumo = com_fat.groupby(["equipe", "vendedor"], as_index=False).agg(
        displays_faturados=("faturado", "sum"), displays_com_foto=("fotografado", "sum"),
        displays_faltando=("faltam", "sum"),
        clientes_com_pendencia=("faltam", lambda s: int((s > 0).sum())))
    resumo["displays_com_foto"] = resumo[["displays_com_foto", "displays_faturados"]].min(axis=1)
    resumo["cobertura_pct"] = (resumo["displays_com_foto"] / resumo["displays_faturados"] * 100).round(1)
    resumo = resumo.sort_values("displays_faltando", ascending=False)

    return {
        "Resumo por vendedor": resumo,
        "Faltantes": faltantes,
        "Sem pendências": ok,
        "Foto sem faturamento": sem_faturamento,
        "Não considerados": nao_considerados.merge(clientes, on="cod_cliente", how="left"),
        "De-para produtos": de_para,
    }


def exportar(resultado: dict, saida: Path):
    from openpyxl.styles import Font, PatternFill

    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        for aba, df in resultado.items():
            df.to_excel(w, sheet_name=aba[:31], index=False)
            ws = w.sheets[aba[:31]]
            for cel in ws[1]:
                cel.font = Font(bold=True, color="FFFFFF")
                cel.fill = PatternFill("solid", fgColor="1F4E78")
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col) + 2, 50)
            ws.freeze_panes = "A2"


def main():
    pasta_padrao = Path(__file__).parent / "dados_exemplo"
    p = argparse.ArgumentParser(description="Aponta displays faturados que ainda não têm foto de instalação.")
    p.add_argument("--pasta", type=Path, default=pasta_padrao)
    p.add_argument("--corte", default="2026-01-01", help="considera só fotos a partir desta data (AAAA-MM-DD)")
    p.add_argument("--limiar", type=float, default=0.8, help="compatibilidade mínima no de-para (0 a 1)")
    p.add_argument("--saida", type=Path, default=Path("rastreio_displays.xlsx"))
    args = p.parse_args()

    fat = pd.read_csv(args.pasta / "faturamento.csv", sep=";", dtype={"cod_cliente": str})
    fotos = pd.read_csv(args.pasta / "fotos_instalacao.csv", sep=";", dtype={"cod_cliente": str})
    clientes = pd.read_csv(args.pasta / "clientes.csv", sep=";", dtype=str)

    resultado = rastrear(fat, fotos, clientes, args.corte, args.limiar)
    exportar(resultado, args.saida)

    print("De-para automático:")
    print(resultado["De-para produtos"].to_string(index=False))
    print("\nPendências por vendedor:")
    print(resultado["Resumo por vendedor"].to_string(index=False))
    print(f"\nArquivo gerado: {args.saida}")


if __name__ == "__main__":
    main()
