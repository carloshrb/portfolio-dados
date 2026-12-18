"""
Atualização de Hierarquia da Industria B
----------------------------------------
Entradas (pasta base):
  BI\\*.xlsx                 -> aba "Planilha com todos" (hierarquia + meta) e aba "Plan1" (Banco de Vendedores / CPF)
  Relatorio Promotor\\*.xls  -> relatório de colaboradores (promotores e coordenadores de merchandising)
  Dados do site\\*.xlsx      -> relatório de usuários exportado do portal da indústria (Moderação de Usuários > Exportar)

Saída (pasta base):
  Atualizacao_hierarquia_Industria_B (Mês).xlsx  -> abas SUL, CAPITAL, LAGOS + Inconsistências + Resumo
  Para subir (Mês)\\<ABA>.xlsx                  -> um arquivo por aba, no layout de importação da indústria

Versão de portfólio: nomes de empresas, pessoas, CPFs e CNPJs são fictícios. O robô que baixava o relatório
do portal foi retirado; o arquivo é lido da pasta "Dados do site".
"""
import os
import re
import sys
import glob
import time
from datetime import datetime

import pandas as pd

# =============================================================================
# 1. CONFIGURAÇÃO (editar aqui quando algo mudar)
# =============================================================================
CAMINHO_BASE = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "dados_exemplo", "industria_b")
CAMINHO_BI = os.path.join(CAMINHO_BASE, "BI")
CAMINHO_PROMOTOR = os.path.join(CAMINHO_BASE, "Relatorio Promotor")
CAMINHO_SITE = os.path.join(CAMINHO_BASE, "Dados do site")  # Relatório de usuários moderador (export do portal da indústria)

ABA_BI_HIERARQUIA = "Planilha com todos"
ABA_BI_BANCO = "Plan1"

# CPF do superior de gerentes e coordenadores de merchandising (valor fixo)
CPF_SUPERIOR_TOPO = "111.222.333-44"  # fictício
NOME_SUPERIOR_TOPO = "Gerente Nacional Exemplo"  # nome como aparece no campo "Usuário Superior" do site

# Aba -> distribuidor (campo "Distribuidores" do cadastro no site)
DISTRIBUIDOR_POR_ABA = {
    "CAPITAL": "00.000.000/0001-01 - DISTRIBUIDORA EXEMPLO CAPITAL",
    "SUL": "00.000.000/0002-02 - DISTRIBUIDORA EXEMPLO SUL",
    "LAGOS": "00.000.000/0003-03 - DISTRIBUIDORA EXEMPLO LAGOS",
}

# Perfil da hierarquia -> como aparece no campo "Perfil" do site
PERFIL_SITE = {
    "VENDEDOR BRONZE": "Vendedor Bronze",
    "SUPERVISOR": "Supervisor",
    "GERENTE": "Gerente",
    "PROMOTOR": "Promotor",
    "COORD. MERCH": "Coord. Merch",
}

# Gerência do BI -> aba de saída
MAPA_GERENCIA = {
    "ALIM GER CAPITAL": "CAPITAL",
    "ALIM GER SUL": "SUL",
    "ALIM GER LAGOS": "LAGOS",
}

# Restrição de equipes por aba (aba que não estiver aqui pega todas as equipes da gerência)
EQUIPES_POR_ABA = {
    "LAGOS": ["ALIM LAGOS 1"],
}

# Equipes que NUNCA entram, mesmo sendo da gerência da aba
EQUIPES_EXCLUIDAS_POR_ABA = {
    "SUL": ["ALIM SUL SERRA"],
}

# Prefixo entre parênteses no nome do promotor -> aba de saída
# Qualquer outro prefixo do relatório é ignorado.
MAPA_PREFIXO_PROMOTOR = {
    "DIST ALIM": "CAPITAL",
    "SERRA LAGOS": "LAGOS",
    "SUL": "SUL",
}
PREFIXO_COORDENADOR = "SUPERVISOR"

ORDEM_ABAS = ["SUL", "CAPITAL", "LAGOS"]

# Códigos que nunca entram (mesma ideia da Industria A). Ex.: ['9000', '9001']
CODIGOS_IGNORADOS = []

PERFIL_VENDEDOR = "VENDEDOR BRONZE"
PERFIL_SUPERVISOR = "SUPERVISOR"
PERFIL_GERENTE = "GERENTE"
PERFIL_PROMOTOR = "PROMOTOR"
PERFIL_COORDENADOR = "Coord. Merch"

COLUNAS_SAIDA = ["CPF Usuário*", "CPF Superior*", "Nome do Usuário*", "Código Externo", "Perfil*"]

MESES = {1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril", 5: "Maio", 6: "Junho",
         7: "Julho", 8: "Agosto", 9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro"}
MES_ATUAL = MESES[datetime.now().month]
ARQUIVO_SAIDA = os.path.join(CAMINHO_BASE, f"Atualizacao_hierarquia_Industria_B ({MES_ATUAL}).xlsx")
PASTA_SEPARADOS = os.path.join(CAMINHO_BASE, f"Para subir ({MES_ATUAL})")


# =============================================================================
# 2. FUNÇÕES DE APOIO
# =============================================================================
def limpar_codigo(serie):
    s = serie.astype(str).str.strip().str.upper().str.replace(r"\.0$", "", regex=True)
    return s.replace(["NAN", "NONE", "", "NULL", "<NA>"], pd.NA)


def formatar_cpf(valor):
    """Qualquer formato (número, texto com ou sem máscara) -> 000.000.000-00. Inválido -> NA."""
    if pd.isna(valor):
        return pd.NA
    digitos = re.sub(r"\D", "", re.sub(r"\.0$", "", str(valor).strip()))
    if not digitos or set(digitos) == {"0"} or len(digitos) > 11:
        return pd.NA
    d = digitos.zfill(11)
    return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"


def limpar_nome(nome):
    if pd.isna(nome):
        return pd.NA
    nome = re.sub(r"\s+", " ", str(nome)).strip()
    nome = re.sub(r"\bVAGO\b\s*", "", nome).strip()  # "ALAG.A04 VAGO ANA..." -> "ALAG.A04 ANA..."
    return nome or pd.NA


def separar_prefixo(nome):
    """'(DIST ALIM) FULANO' -> ('DIST ALIM', 'FULANO'). Sem prefixo -> (None, nome)."""
    if pd.isna(nome):
        return None, pd.NA
    nome = re.sub(r"\s+", " ", str(nome)).strip()
    m = re.match(r"^\(([^)]*)\)\s*(.*)$", nome)
    if not m:
        return None, nome
    return m.group(1).strip().upper(), m.group(2).strip()


def localizar_cabecalho(df_bruto, marcadores, linhas=20):
    for i, row in df_bruto.head(linhas).iterrows():
        valores = set(row.astype(str).str.strip().str.upper())
        if any(m in valores for m in marcadores):
            df = df_bruto.iloc[i + 1:].reset_index(drop=True)
            df.columns = row.astype(str).str.strip()
            return df.loc[:, ~df.columns.isin(["nan", "None", ""])]
    return None


def arquivos_validos(pasta, extensoes):
    lista = []
    for arq in glob.glob(os.path.join(pasta, "*.*")):
        nome = os.path.basename(arq)
        if nome.startswith(("~", ".")) or not nome.lower().endswith(extensoes):
            continue
        lista.append(arq)
    return sorted(lista, key=os.path.getmtime, reverse=True)  # mais recente primeiro


def ler_planilha(arq, aba=0):
    try:
        return pd.read_excel(arq, sheet_name=aba, header=None, dtype=str)
    except Exception:
        # Alguns sistemas exportam ".xls" que na verdade é HTML
        if aba == 0:
            tabelas = pd.read_html(arq, header=None)
            return tabelas[0].astype(str).replace("nan", pd.NA)
        raise


# =============================================================================
# 3. LEITURA DAS FONTES
# =============================================================================
def carregar_bi():
    arquivos = arquivos_validos(CAMINHO_BI, (".xlsx", ".xls", ".xlsm"))
    if not arquivos:
        raise FileNotFoundError(f"Nenhum arquivo do BI em: {CAMINHO_BI}")
    arq = arquivos[0]
    if len(arquivos) > 1:
        print(f"Aviso: há {len(arquivos)} arquivos na pasta BI. Usando o mais recente: {os.path.basename(arq)}")

    hier = localizar_cabecalho(ler_planilha(arq, ABA_BI_HIERARQUIA), {"CÓDIGO VENDEDOR", "META FABRICANTE VALOR"})
    if hier is None:
        raise ValueError(f"Cabeçalho não encontrado na aba '{ABA_BI_HIERARQUIA}' de {arq}")
    banco = localizar_cabecalho(ler_planilha(arq, ABA_BI_BANCO), {"CODVEND", "CPF"})
    if banco is None:
        raise ValueError(f"Cabeçalho não encontrado na aba '{ABA_BI_BANCO}' de {arq}")

    for col in ["Gerência", "Equipe", "Código Vendedor", "Cod Gerente", "Sup Código",
                "Vendedor", "Categoria", "Meta Fabricante Valor"]:
        if col not in hier.columns:
            raise KeyError(f"Coluna '{col}' não encontrada na aba '{ABA_BI_HIERARQUIA}'.")
    for col in ["CodVend", "Vend", "CPF", "Categ"]:
        if col not in banco.columns:
            raise KeyError(f"Coluna '{col}' não encontrada na aba '{ABA_BI_BANCO}'.")

    hier = hier.dropna(subset=["Código Vendedor"]).copy()
    for col in ["Código Vendedor", "Cod Gerente", "Sup Código"]:
        hier[col] = limpar_codigo(hier[col])
    hier["Gerência"] = hier["Gerência"].astype(str).str.strip().str.upper()
    hier["Equipe"] = hier["Equipe"].astype(str).str.strip()
    hier["Categoria"] = hier["Categoria"].astype(str).str.strip().str.upper()
    hier["Meta"] = pd.to_numeric(hier["Meta Fabricante Valor"], errors="coerce").fillna(0)
    hier = hier[~hier["Código Vendedor"].isin(CODIGOS_IGNORADOS)]

    banco = banco.copy()
    banco["CodVend"] = limpar_codigo(banco["CodVend"])
    banco = banco.dropna(subset=["CodVend"])
    banco["CPF_fmt"] = banco["CPF"].apply(formatar_cpf)
    banco["Nome"] = banco["Vend"].apply(limpar_nome)
    return hier, banco, os.path.basename(arq)


def carregar_promotores():
    arquivos = arquivos_validos(CAMINHO_PROMOTOR, (".xls", ".xlsx", ".csv"))
    if not arquivos:
        raise FileNotFoundError(f"Nenhum relatório de promotor em: {CAMINHO_PROMOTOR}")
    arq = arquivos[0]
    if len(arquivos) > 1:
        print(f"Aviso: há {len(arquivos)} arquivos na pasta Relatorio Promotor. Usando o mais recente: {os.path.basename(arq)}")
    bruto = pd.read_csv(arq, sep=None, engine="python", header=None, dtype=str) if arq.lower().endswith(".csv") else ler_planilha(arq)
    df = localizar_cabecalho(bruto, {"COLABORADOR", "CPF"})
    if df is None:
        raise ValueError(f"Cabeçalho não encontrado no relatório de promotor: {arq}")
    for col in ["Colaborador", "Supervisor", "CPF"]:
        if col not in df.columns:
            raise KeyError(f"Coluna '{col}' não encontrada no relatório de promotor.")
    df = df.dropna(subset=["Colaborador"]).copy()
    if "Status" in df.columns:
        df = df[df["Status"].astype(str).str.strip().str.upper() == "ATIVO"]
    sep = df["Colaborador"].apply(separar_prefixo)
    df["Prefixo"] = sep.str[0]
    df["Nome"] = sep.str[1]
    sup = df["Supervisor"].apply(separar_prefixo)
    df["Nome_Supervisor"] = sup.str[1].astype(str).str.upper()
    df["CPF_fmt"] = df["CPF"].apply(formatar_cpf)
    return df, os.path.basename(arq)


def carregar_site():
    """Usuários já cadastrados no site. Retorna None se a pasta estiver vazia."""
    if not os.path.isdir(CAMINHO_SITE):
        print(f"Aviso: pasta do site não encontrada ({CAMINHO_SITE}). Aba de cadastro não será gerada.")
        return None, None
    arquivos = arquivos_validos(CAMINHO_SITE, (".xlsx", ".xls", ".csv"))
    if not arquivos:
        print(f"Aviso: nenhum arquivo em {CAMINHO_SITE}. Aba de cadastro não será gerada.")
        return None, None
    arq = arquivos[0]
    if len(arquivos) > 1:
        print(f"Aviso: há {len(arquivos)} arquivos na pasta Dados do site. Usando o mais recente: {os.path.basename(arq)}")
    bruto = pd.read_csv(arq, sep=None, engine="python", header=None, dtype=str) if arq.lower().endswith(".csv") else ler_planilha(arq)
    df = localizar_cabecalho(bruto, {"CPF / CNPJ", "CPF"})
    if df is None:
        raise ValueError(f"Cabeçalho não encontrado no relatório do site: {arq}")
    col_cpf = "CPF / CNPJ" if "CPF / CNPJ" in df.columns else "CPF"
    df = df.copy()
    df["CPF_fmt"] = df[col_cpf].apply(formatar_cpf)
    df = df.dropna(subset=["CPF_fmt"])
    for col in ["Nome", "Perfil", "Status", "Revenda"]:
        if col not in df.columns:
            df[col] = pd.NA
    df["Status"] = df["Status"].astype(str).str.strip()
    # Se o mesmo CPF aparecer mais de uma vez, prioriza o cadastro Ativo
    df["_ordem"] = df["Status"].str.upper().map({"ATIVO": 0, "CADASTRO PENDENTE": 1}).fillna(2)
    df = df.sort_values("_ordem").drop_duplicates("CPF_fmt").drop(columns="_ordem")
    return df, os.path.basename(arq)


def comparar_com_site(saidas, site):
    """Uma linha por pessoa da hierarquia que precisa de ação no site."""
    # CPF -> nome do superior (primeiro como está no site, senão como está na hierarquia)
    nome_por_cpf = {}
    for df in saidas.values():
        nome_por_cpf.update(dict(zip(df["CPF Usuário*"], df["Nome do Usuário*"])))
    nome_por_cpf.update(dict(zip(site["CPF_fmt"], site["Nome"])))
    if NOME_SUPERIOR_TOPO:
        nome_por_cpf[CPF_SUPERIOR_TOPO] = NOME_SUPERIOR_TOPO

    linhas = []
    for aba, df in saidas.items():
        m = df.merge(site[["CPF_fmt", "Nome", "Perfil", "Status", "Revenda"]],
                     left_on="CPF Usuário*", right_on="CPF_fmt", how="left")
        for _, r in m.iterrows():
            acoes = []
            if pd.isna(r["CPF_fmt"]):
                acoes.append("Cadastrar no site")
            else:
                st = str(r["Status"]).upper()
                if st == "INATIVO":
                    acoes.append("Reativar no site (está Inativo)")
                elif st == "CADASTRO PENDENTE":
                    acoes.append("Cadastro pendente de aprovação")
                perfil_h = str(r["Perfil*"]).strip().upper()
                perfil_s = str(r["Perfil"]).strip().upper()
                if perfil_h != perfil_s:
                    acoes.append(f"Perfil diferente (site: {r['Perfil']})")
            if acoes:
                cpf_sup = r["CPF Superior*"]
                cod = r["Código Externo"]
                linhas.append({
                    "Aba": aba,
                    "Ação": " | ".join(acoes),
                    "CPF*": r["CPF Usuário*"],
                    "Nome*": r["Nome do Usuário*"],
                    "Perfil*": PERFIL_SITE.get(str(r["Perfil*"]).upper(), r["Perfil*"]),
                    "Informar Código Externo": "Sim" if not pd.isna(cod) else "Não",
                    "Código Externo": cod,
                    "Usuário Superior": nome_por_cpf.get(cpf_sup, pd.NA),
                    "CPF do Usuário Superior": cpf_sup,
                    "Distribuidor": DISTRIBUIDOR_POR_ABA.get(aba, pd.NA),
                    "Status no site": r["Status"] if not pd.isna(r["CPF_fmt"]) else "Não cadastrado",
                })
    cols = ["Aba", "Ação", "CPF*", "Nome*", "Perfil*", "Informar Código Externo", "Código Externo",
            "Usuário Superior", "CPF do Usuário Superior", "Distribuidor", "Status no site"]
    out = pd.DataFrame(linhas, columns=cols)
    if not out.empty:
        prioridade = out["Ação"].str.startswith("Cadastrar").map({True: 0, False: 1})
        out = out.assign(_p=prioridade).sort_values(["_p", "Aba"]).drop(columns="_p")
    return out


# =============================================================================
# 4. MONTAGEM DA HIERARQUIA
# =============================================================================
def montar():
    hier, banco, nome_bi = carregar_bi()
    promo, nome_promo = carregar_promotores()

    erros = []

    def erro(aba, codigo, nome, perfil, problema):
        erros.append({"Aba": aba, "Código": codigo, "Nome": nome, "Perfil": perfil, "Problema": problema})

    # Banco: código -> CPF / nome (se houver código repetido, fica o primeiro e registra)
    dup_banco = banco[banco.duplicated("CodVend", keep=False)]
    for cod in dup_banco["CodVend"].unique():
        erro("-", cod, None, "-", "Código repetido no Banco de Vendedores (Plan1); usado o primeiro.")
    banco_u = banco.drop_duplicates("CodVend")
    cpf_de = dict(zip(banco_u["CodVend"], banco_u["CPF_fmt"]))
    nome_de = dict(zip(banco_u["CodVend"], banco_u["Nome"]))

    # Nome do BI como reserva quando o código não está no Banco
    nome_bi_de = dict(zip(hier["Código Vendedor"], hier["Vendedor"].apply(limpar_nome)))

    def cpf(cod):
        return cpf_de.get(cod, pd.NA)

    def nome(cod):
        n = nome_de.get(cod, pd.NA)
        return n if not pd.isna(n) else nome_bi_de.get(cod, pd.NA)

    # Gerência fora do mapa
    for g in sorted(set(hier["Gerência"]) - set(MAPA_GERENCIA)):
        erro("-", None, g, "-", "Gerência do BI sem aba definida em MAPA_GERENCIA; ignorada.")
    hier = hier[hier["Gerência"].isin(MAPA_GERENCIA)].copy()
    hier["Aba"] = hier["Gerência"].map(MAPA_GERENCIA)

    # Regra: só vendedores com meta > 0
    vend = hier[(hier["Categoria"] == "VENDEDOR") & (hier["Meta"] > 0)].copy()

    # Regra: em algumas abas só entram equipes específicas
    equipe_up = vend["Equipe"].str.upper()
    fora_equipe = pd.Series(False, index=vend.index)
    for aba_r, equipes in EQUIPES_POR_ABA.items():
        permitidas = {e.strip().upper() for e in equipes}
        fora_equipe |= (vend["Aba"] == aba_r) & ~equipe_up.isin(permitidas)
    for aba_r, equipes in EQUIPES_EXCLUIDAS_POR_ABA.items():
        excluidas = {e.strip().upper() for e in equipes}
        fora_equipe |= (vend["Aba"] == aba_r) & equipe_up.isin(excluidas)
    qtd_fora_equipe = int(fora_equipe.sum())
    vend = vend[~fora_equipe]

    linhas = {aba: [] for aba in ORDEM_ABAS}

    for aba in ORDEM_ABAS:
        v = vend[vend["Aba"] == aba].sort_values("Código Vendedor")  # mesma ordem (texto) da planilha manual

        # --- Vendedores
        for _, r in v.iterrows():
            cod, sup = r["Código Vendedor"], r["Sup Código"]
            if cod not in cpf_de:
                erro(aba, cod, nome(cod), PERFIL_VENDEDOR, "Vendedor com meta no BI, ausente no Banco de Vendedores.")
            if pd.isna(sup):
                erro(aba, cod, nome(cod), PERFIL_VENDEDOR, "Vendedor sem Sup Código no BI.")
            linhas[aba].append([cpf(cod), cpf(sup) if not pd.isna(sup) else pd.NA, nome(cod), cod, PERFIL_VENDEDOR])

        # --- Supervisores (só os que têm vendedor com meta), na ordem da equipe
        sups = (v.dropna(subset=["Sup Código"])
                 .sort_values(["Equipe", "Código Vendedor"])
                 .drop_duplicates("Sup Código")[["Sup Código", "Cod Gerente"]])
        for _, r in sups.iterrows():
            sup, ger = r["Sup Código"], r["Cod Gerente"]
            if sup not in cpf_de:
                erro(aba, sup, nome(sup), PERFIL_SUPERVISOR, "Supervisor ausente no Banco de Vendedores.")
            linhas[aba].append([cpf(sup), cpf(ger) if not pd.isna(ger) else pd.NA, nome(sup), sup, PERFIL_SUPERVISOR])

        # --- Gerente(s)
        for ger in v["Cod Gerente"].dropna().drop_duplicates():
            if ger not in cpf_de:
                erro(aba, ger, nome(ger), PERFIL_GERENTE, "Gerente ausente no Banco de Vendedores.")
            linhas[aba].append([cpf(ger), CPF_SUPERIOR_TOPO, nome(ger), ger, PERFIL_GERENTE])

    # --- Promotores e coordenadores
    coords = promo[promo["Prefixo"] == PREFIXO_COORDENADOR]
    cpf_coord = dict(zip(coords["Nome"].astype(str).str.upper(), coords["CPF_fmt"]))
    nome_coord = dict(zip(coords["Nome"].astype(str).str.upper(), coords["Nome"]))

    promotores = promo[promo["Prefixo"].isin(MAPA_PREFIXO_PROMOTOR)].copy()
    promotores["Aba"] = promotores["Prefixo"].map(MAPA_PREFIXO_PROMOTOR)
    ignorados = promo[~promo["Prefixo"].isin(list(MAPA_PREFIXO_PROMOTOR) + [PREFIXO_COORDENADOR])]

    for aba in ORDEM_ABAS:
        p = promotores[promotores["Aba"] == aba]
        coords_aba = []
        for _, r in p.iterrows():
            sup_nome = r["Nome_Supervisor"]
            cpf_sup = cpf_coord.get(sup_nome, pd.NA)
            if pd.isna(cpf_sup):
                erro(aba, None, r["Nome"], PERFIL_PROMOTOR, f"Coordenador '{sup_nome}' sem CPF no relatório de promotor.")
            if pd.isna(r["CPF_fmt"]):
                erro(aba, None, r["Nome"], PERFIL_PROMOTOR, "Promotor sem CPF válido no relatório.")
            linhas[aba].append([r["CPF_fmt"], cpf_sup, r["Nome"], pd.NA, PERFIL_PROMOTOR])
            if sup_nome not in coords_aba:
                coords_aba.append(sup_nome)
        for c in coords_aba:
            if c in cpf_coord:
                linhas[aba].append([cpf_coord[c], CPF_SUPERIOR_TOPO, nome_coord[c], pd.NA, PERFIL_COORDENADOR])
            else:
                erro(aba, None, c, PERFIL_COORDENADOR, "Coordenador não encontrado como linha própria no relatório de promotor.")

    saidas = {aba: pd.DataFrame(linhas[aba], columns=COLUNAS_SAIDA) for aba in ORDEM_ABAS}

    # Validações finais por aba
    for aba, df in saidas.items():
        for _, r in df[df["CPF Usuário*"].isna()].iterrows():
            erro(aba, r["Código Externo"], r["Nome do Usuário*"], r["Perfil*"], "CPF do usuário vazio.")
        for _, r in df[df["CPF Superior*"].isna()].iterrows():
            erro(aba, r["Código Externo"], r["Nome do Usuário*"], r["Perfil*"], "CPF do superior vazio.")
        dup = df[df["CPF Usuário*"].notna() & df.duplicated("CPF Usuário*", keep=False)]
        for _, r in dup.iterrows():
            erro(aba, r["Código Externo"], r["Nome do Usuário*"], r["Perfil*"], "CPF repetido na aba.")
        # Código Externo como número (igual à planilha manual)
        df["Código Externo"] = pd.to_numeric(df["Código Externo"], errors="coerce").astype("Int64")

    # CPF em mais de uma aba
    todas = pd.concat([d.assign(Aba=a) for a, d in saidas.items()])
    multi = todas.dropna(subset=["CPF Usuário*"]).groupby("CPF Usuário*")["Aba"].nunique()
    for c in multi[multi > 1].index:
        r = todas[todas["CPF Usuário*"] == c].iloc[0]
        erro(", ".join(sorted(todas.loc[todas["CPF Usuário*"] == c, "Aba"].unique())),
             None, r["Nome do Usuário*"], r["Perfil*"], "Mesmo CPF aparece em mais de uma aba.")

    # Resumo
    resumo = []
    for aba, df in saidas.items():
        cont = df["Perfil*"].value_counts()
        resumo.append({"Aba": aba, **{p: int(cont.get(p, 0)) for p in
                       [PERFIL_VENDEDOR, PERFIL_SUPERVISOR, PERFIL_GERENTE, PERFIL_PROMOTOR, PERFIL_COORDENADOR]},
                       "Total": len(df)})
    df_resumo = pd.DataFrame(resumo)
    info = pd.DataFrame({
        "Item": ["Arquivo BI", "Relatório promotor", "Gerado em",
                 "Vendedores no BI sem meta (fora)", "Vendedores com meta em equipe não permitida (fora)",
                 "Colaboradores do relatório com outros prefixos (fora)"],
        "Valor": [nome_bi, nome_promo, datetime.now().strftime("%d/%m/%Y %H:%M"),
                  int(((hier["Categoria"] == "VENDEDOR") & (hier["Meta"] <= 0)).sum()), qtd_fora_equipe,
                  len(ignorados)],
    })
    df_erros = pd.DataFrame(erros, columns=["Aba", "Código", "Nome", "Perfil", "Problema"])
    return saidas, df_erros, df_resumo, info


# =============================================================================
# 5. EXPORTAÇÃO
# =============================================================================
def ajustar_largura(ws, df):
    for i, col in enumerate(df.columns):
        largura = max([len(str(col))] + [len(str(x)) for x in df[col].astype(object).fillna("")]) + 2
        ws.set_column(i, i, min(largura, 60))


def _escrever(caminho, abas):
    with pd.ExcelWriter(caminho, engine="xlsxwriter") as w:
        for nome_aba, df in abas.items():
            df.to_excel(w, sheet_name=nome_aba[:31], index=False)
            ajustar_largura(w.sheets[nome_aba[:31]], df)


def gravar(caminho, abas):
    """Grava o arquivo. Se ele estiver aberto no Excel, salva uma cópia com a hora no nome."""
    try:
        _escrever(caminho, abas)
        return caminho
    except PermissionError:
        base, ext = os.path.splitext(caminho)
        alternativo = f"{base} {datetime.now().strftime('%Hh%M')}{ext}"
        _escrever(alternativo, abas)
        print(f"[AVISO] '{os.path.basename(caminho)}' está aberto no Excel. Salvo como: {os.path.basename(alternativo)}")
        return alternativo


def fechar_arquivos_excel_da_pasta():
    """
    Fecha no Excel apenas as planilhas que estão dentro de CAMINHO_BASE
    (BI, relatório de promotor, Dados do site, arquivo gerado, Para subir).
    Outras planilhas abertas não são tocadas. Fecha SEM salvar.
    """
    try:
        import win32com.client
    except ImportError:
        print("[AVISO] pywin32 não instalado; não foi possível fechar arquivos abertos no Excel.")
        return
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
    except Exception:
        return  # Excel não está aberto

    base = os.path.normcase(os.path.abspath(CAMINHO_BASE))
    fechados = []
    for i in range(excel.Workbooks.Count, 0, -1):
        wb = excel.Workbooks(i)
        try:
            caminho = os.path.normcase(os.path.abspath(wb.FullName))
        except Exception:
            continue
        if caminho.startswith(base + os.sep):
            nome = wb.Name
            try:
                wb.Close(SaveChanges=False)
                fechados.append(nome)
            except Exception as e:
                print(f"[AVISO] Não consegui fechar '{nome}': {e}")
    for nome in fechados:
        print(f"[INFO] Fechado no Excel (sem salvar): {nome}")
    if fechados:
        time.sleep(1)  # dá tempo do Windows liberar os arquivos
    try:
        if excel.Workbooks.Count == 0:
            excel.Quit()
    except Exception:
        pass


def main():
    fechar_arquivos_excel_da_pasta()

    saidas, df_erros, df_resumo, info = montar()

    abas = dict(saidas)
    abas["Inconsistências"] = df_erros if not df_erros.empty else pd.DataFrame({"Problema": ["Nenhuma inconsistência encontrada."]})
    site, nome_site = carregar_site()
    if site is not None:
        df_site = comparar_com_site(saidas, site)
        abas["Cadastro Site"] = df_site if not df_site.empty else pd.DataFrame(
            {"Ação": ["Todos da hierarquia já estão cadastrados e ativos no site, com o perfil correto."]})
        cadastrar = int(df_site["Ação"].str.contains("Cadastrar").sum()) if not df_site.empty else 0
        df_resumo["Precisa cadastrar no site"] = df_resumo["Aba"].map(
            df_site[df_site["Ação"].str.contains("Cadastrar")].groupby("Aba").size() if not df_site.empty else {}
        ).fillna(0).astype(int)
        info = pd.concat([info, pd.DataFrame({"Item": ["Relatório do site", "Pessoas sem cadastro no site",
                                                       "Pessoas com outra pendência no site"],
                                              "Valor": [nome_site, cadastrar, len(df_site) - cadastrar]})],
                         ignore_index=True)
    abas["Resumo"] = df_resumo
    abas["Fontes"] = info
    arquivo_gerado = gravar(ARQUIVO_SAIDA, abas)

    os.makedirs(PASTA_SEPARADOS, exist_ok=True)
    for aba, df in saidas.items():
        gravar(os.path.join(PASTA_SEPARADOS, f"{aba}.xlsx"), {"Sheet1": df})

    print(df_resumo.to_string(index=False))
    print(f"\nInconsistências: {len(df_erros)}")
    print(f"Arquivo consolidado: {arquivo_gerado}")
    print(f"Arquivos para subir: {PASTA_SEPARADOS}")
    if hasattr(os, "startfile"):
        os.startfile(arquivo_gerado)


if __name__ == "__main__":
    main()