import os
import re
import time
import unicodedata
from difflib import SequenceMatcher
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import sys

try:
    import win32com.client as win32
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

# ==============================================================================
# 1. CONFIGURAÇÕES DE DIRETÓRIOS E ARQUIVOS
# ==============================================================================
BASE_DIR = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "dados_exemplo")
PASTA_BI = os.path.join(BASE_DIR, "BI")
PASTA_APPFOTOS = os.path.join(BASE_DIR, "AppFotos")
ARQUIVO_SAIDA = os.path.join(BASE_DIR, "Acompanhamento Displays Industria B Merchan.xlsx")

DATA_CORTE_APPFOTOS = pd.Timestamp("2026-01-01")  # Considera capturas de 2026 em diante
LIMIAR_COMPATIBILIDADE = 0.80  # Considera apenas compatibilidade > 80%
PEDIDO_NAO_ENCONTRADO = "N° do pedido não encontrado"

# 1º critério de desempate: equipes/participantes da pasta dedicada
EQUIPES_PASTA_DEDICADA = [
    "ALIM LAGOS KA 1",
    "ALIM CAPITAL SM 1",
    "ALIM CAPITAL MED 1",
    "ALIM SUL KA 1",
]

# Regras Fixas de CNPJ -> Vendedor (Sobrepõe Base Clientes)
CNPJS_FIXOS = {
    "00000000000101": {"Cod Vend": "LOJA", "Vendedor": "IN LOJA"}  # CNPJ fictício da própria distribuidora
}

# Vazio por padrão: tudo é cruzado automaticamente.
DE_PARA_MANUAL = {}

# Dicionário de abreviações/siglas usadas entre BI, Produtos Industria e AppFotos
SINONIMOS_ABREVIACOES = {
    "POLIONDAS": "POLI",
    "ROUPAGEM": "RPG",
    "ARAMADO": "ARM",
    "HALLOWEEN": "HLW",
    "DIA DAS CRIANCAS": "DDC",
    "CRIANCA": "DDC",
    "CRIANCAS": "DDC",
    "GANCHOS": "GANCHO",
}

# Itens exatos que não devem ser cobrados como faltantes
ITENS_EXATOS_NAO_CONSIDERADOS = [
    "BRINDE GRILL ELETRICO CHAPA COM ABERTURA 180",
    "BRINDE PANELA DE PRESSAO ELETRICA 6L 127V",
    "BRINDE CAIXA DE SOM BLUETOOTH A PROVA D AGUA",
    "BRINDES TV 40 FHD LED",
    "VENTILADOR 48 CM 5 PAS DE PAREDE",
    "BRINDE FONE DE OUVIDO GAMER",
    "KIT CARREGADOR DE PAREDE 20W",
    "FLYERS CUPOM INDUSTRIA",
    "PCT C/ 20 CLIP STRIP - SEM TESTEIRA INDUSTRIA SORRIA",
    "PCT C/ 25 ORGANIZADOR DE GONDOLA AJUSTAVEL",
    "PCT C/ 25 CLIP STRIP INDUSTRIA PASCOA",
    "PCT C/ 20 WOBBLER INDUSTRIA PASCOA",
    "PCT C/ 25 CLIP STRIP COM BOLSA COBERTURA INDUSTRIA",
    "PCT C/ 20 CLIP STRIP INDUSTRIA",
    "CLIP STRIP SEM TESTEIRA INDUSTRIA",
    "BOBINA DE FORRACAO INDUSTRIA HALLOWEEN",
    "BANDEIROLA 25MTS JUNINO 2025",
]

PREFIXOS_PREVENTIVOS = [
    "BRINDE ", "BRINDES ", "FLYERS ", "FLYER ", "CLIP STRIP",
    "PCT C/ 20 CLIP STRIP", "PCT C/ 25 CLIP STRIP",
    "PCT C/ 25 ORGANIZADOR DE GONDOLA", "PCT C/ 20 WOBBLER",
    "VENTILADOR ", "KIT CARREGADOR ", "BOBINA DE FORRACAO", "BANDEIROLA",
]

def fechar_arquivos_excel_abertos(caminhos_alvo):
    """
    Fecha no Excel ativo apenas os arquivos listados em `caminhos_alvo`
    (comparando por caminho completo normalizado ou nome do arquivo).
    """
    if os.name != "nt" or not HAS_WIN32COM or not caminhos_alvo:
        return

    alvos_norm = {os.path.normcase(os.path.abspath(p)) for p in caminhos_alvo}
    nomes_alvo = {os.path.normcase(os.path.basename(p)) for p in caminhos_alvo}

    try:
        excel = win32.GetActiveObject("Excel.Application")
    except Exception:
        return

    fechados = 0
    try:
        for wb in list(excel.Workbooks):
            try:
                wb_full = os.path.normcase(os.path.abspath(wb.FullName))
                wb_name = os.path.normcase(os.path.basename(wb.Name))

                if wb_full in alvos_norm or wb_name in nomes_alvo:
                    eh_saida = wb_full == os.path.normcase(os.path.abspath(ARQUIVO_SAIDA))
                    salvar = bool(eh_saida and not wb.ReadOnly)
                    wb.Close(SaveChanges=salvar)
                    fechados += 1
            except Exception as e:
                print(f"Aviso ao tentar fechar workbook aberto: {e}")
    finally:
        excel = None

    if fechados > 0:
        print(f"Fechado(s) {fechados} arquivo(s) Excel em uso antes do processamento.")
        time.sleep(0.5)

def normalizar_texto(texto):
    if pd.isna(texto):
        return ""
    s = str(texto).strip().upper()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def normalizar_codigo(codigo):
    if pd.isna(codigo):
        return ""
    s = re.sub(r"\.0$", "", str(codigo).strip())
    return "" if s.lower() in {"", "nan", "none", "<na>"} else s

def limpar_cnpj(valor):
    if pd.isna(valor):
        return ""
    texto = re.sub(r"\.0$", "", str(valor).strip())
    digitos = re.sub(r"\D", "", texto)
    if not digitos:
        return ""
    return digitos.zfill(14)

def tornar_colunas_unicas(colunas):
    vistos = {}
    resultado = []
    for idx, col in enumerate(colunas):
        nome = str(col).strip()
        if not nome or nome.lower() == "nan":
            nome = f"Coluna_{idx + 1}"
        if nome in vistos:
            vistos[nome] += 1
            resultado.append(f"{nome}_{vistos[nome]}")
        else:
            vistos[nome] = 1
            resultado.append(nome)
    return resultado

EQUIPES_DEDICADAS_NORM = [normalizar_texto(eq) for eq in EQUIPES_PASTA_DEDICADA]
ITENS_EXATOS_NORM = {normalizar_texto(item) for item in ITENS_EXATOS_NAO_CONSIDERADOS}
PREFIXOS_NORM = [normalizar_texto(p) for p in PREFIXOS_PREVENTIVOS]

def chave_prioridade_registro(dict_reg):
    campos_busca = " ".join([
        normalizar_texto(dict_reg.get("Equipe", "")),
        normalizar_texto(dict_reg.get("Vendedor", "")),
        normalizar_texto(dict_reg.get("Cod Vend", "")),
    ])
    if any(eq in campos_busca for eq in EQUIPES_DEDICADAS_NORM):
        return (0, campos_busca)
    if "A05" in campos_busca:
        return (1, campos_busca)
    return (2, campos_busca)

def escolher_melhor_registro_cliente(registros):
    if not registros:
        return {}
    return sorted(registros, key=chave_prioridade_registro)[0]

def classificar_item_nao_considerado(produto):
    prod_norm = normalizar_texto(produto)
    if not prod_norm:
        return None
    if prod_norm in ITENS_EXATOS_NORM:
        return "Lista de não considerados"
    for prefixo in PREFIXOS_NORM:
        if prod_norm.startswith(prefixo):
            return f"Regra preventiva ({prefixo.strip()})"
    return None

def extrair_tokens_relevantes(texto_norm):
    s = texto_norm
    for termo_extenso, sigla in SINONIMOS_ABREVIACOES.items():
        if termo_extenso in s:
            s = s + " " + sigla
        if re.search(rf"\b{re.escape(sigla)}\b", s):
            s = s + " " + termo_extenso
    tokens = s.split()
    stop = {"DISPLAY", "DY", "DP", "INDUSTRIA", "COM", "DE", "C", "PARA", "2025", "2026", "Q1", "25", "26", "NF", "MTL", "MPDV"}
    return {t for t in tokens if t not in stop and len(t) > 1}

def similaridade_sequencial(a, b):
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()

def listar_arquivos_visiveis(pasta, excluir_saida=False):
    arquivos = []
    if not os.path.exists(pasta):
        raise FileNotFoundError(f"Pasta não encontrada: {pasta}")
    saida_abs = os.path.normcase(os.path.abspath(ARQUIVO_SAIDA))
    for nome in os.listdir(pasta):
        caminho = os.path.join(pasta, nome)
        if excluir_saida and os.path.normcase(os.path.abspath(caminho)) == saida_abs:
            continue
        if os.path.isfile(caminho) and not nome.startswith("~$") and not nome.startswith("."):
            if nome.lower().endswith((".xlsx", ".xls", ".xlsm", ".csv")):
                arquivos.append(caminho)
    return arquivos

# ==============================================================================
# 3. LEITURA DE 'Base', 'Base Clientes' E 'Produtos Industria' NA PASTA 'BI'
# ==============================================================================
def carregar_bi(pasta):
    arquivos = listar_arquivos_visiveis(pasta, excluir_saida=True)
    if not arquivos:
        raise ValueError(f"Nenhum arquivo encontrado na pasta: {pasta}")

    dfs = []
    for arq in arquivos:
        nome_arq = os.path.basename(arq)
        if arq.lower().endswith(".csv"):
            df_raw = pd.read_csv(arq, header=None, sep=None, engine="python", dtype=str)
            sheets_to_try = [("CSV", df_raw)]
        else:
            xl = pd.ExcelFile(arq)
            sheets_to_try = []
            abas_ordenadas = sorted(xl.sheet_names, key=lambda s: 0 if normalizar_texto(s) == "BASE" else 1)
            for sh in abas_ordenadas:
                if normalizar_texto(sh) in {"PRODUTOS INDUSTRIA", "BASE CLIENTES", "RESUMO", "DE PARA PRODUTOS", "NAO CONSIDERADOS"}:
                    continue
                sheets_to_try.append((sh, pd.read_excel(arq, sheet_name=sh, header=None, dtype=str)))

        arquivo_valido = False
        for sh_nome, df_raw_sh in sheets_to_try:
            if df_raw_sh is None or df_raw_sh.empty:
                continue
            header_idx = None
            for idx in range(min(len(df_raw_sh), 30)):
                row_vals = {normalizar_texto(v) for v in df_raw_sh.iloc[idx].iloc[:20] if pd.notna(v)}
                if "FAT QTD UN EST" in row_vals or ("PEDIDO" in row_vals and "PRODUTO" in row_vals):
                    header_idx = idx
                    break
            if header_idx is None:
                continue

            # Ajuste dinâmico: apanha até 18 colunas caso a coluna Grupo de Destaque empurre os dados
            df_slice = df_raw_sh.iloc[:, :18]
            cabecalho = tornar_colunas_unicas(df_slice.iloc[header_idx].tolist())
            df_dados = df_slice.iloc[header_idx + 1:].copy().reset_index(drop=True)
            df_dados.columns = cabecalho
            if "Fat Qtd UN Est" in df_dados.columns:
                df_dados["_Arquivo_Origem"] = nome_arq
                dfs.append(df_dados)
                arquivo_valido = True
                break

    if not dfs:
        raise ValueError(f"Nenhuma base de BI válida encontrada em: {pasta}")

    df_bi = pd.concat(dfs, ignore_index=True)
    df_bi["Fat Qtd UN Est"] = pd.to_numeric(df_bi["Fat Qtd UN Est"], errors="coerce")
    df_bi = df_bi[df_bi["Fat Qtd UN Est"].notna()].copy()
    df_bi["Fat Qtd UN Est"] = df_bi["Fat Qtd UN Est"].astype("Int64")

    colunas_int = ["Pedido", "Código Cliente", "Código Produto"]
    for col in colunas_int:
        if col in df_bi.columns:
            df_bi[col] = pd.to_numeric(df_bi[col], errors="coerce").astype("Int64")

    colunas_texto = ["Código Vendedor", "Vendedor", "Sup Código", "Cod Gerente", "Nome", "Etapa do Pedido", "Tipo Pedido", "Produto", "Grupo de Destaque"]
    for col in colunas_texto:
        if col in df_bi.columns:
            df_bi[col] = df_bi[col].fillna("").astype(str).str.strip()

    for col in ["Data Pedido", "Data Faturamento", "Data Entrega"]:
        if col in df_bi.columns:
            df_bi[col] = pd.to_datetime(df_bi[col], dayfirst=True, errors="coerce")

    if "CNPJ CPF" in df_bi.columns:
        df_bi["CNPJ CPF"] = df_bi["CNPJ CPF"].apply(limpar_cnpj)

    return df_bi

def carregar_base_clientes(pasta_bi):
    arquivos = listar_arquivos_visiveis(pasta_bi, excluir_saida=True)
    registros = []
    for arq in arquivos:
        if not arq.lower().endswith((".xlsx", ".xls", ".xlsm")):
            continue
        try:
            xl = pd.ExcelFile(arq)
        except Exception:
            continue
        aba_alvo = next((nome_aba for nome_aba in xl.sheet_names if normalizar_texto(nome_aba) == "BASE CLIENTES"), None)
        if not aba_alvo:
            continue

        df_raw = pd.read_excel(arq, sheet_name=aba_alvo, header=None, dtype=str)
        header_idx = next((idx for idx in range(min(len(df_raw), 30)) if any("CNPJ" in v for v in {normalizar_texto(v) for v in df_raw.iloc[idx] if pd.notna(v)})), None)
        if header_idx is None:
            continue

        cabecalho = tornar_colunas_unicas(df_raw.iloc[header_idx].tolist())
        df_aba = df_raw.iloc[header_idx + 1:].copy().reset_index(drop=True)
        df_aba.columns = cabecalho

        col_cnpj = next((c for c in df_aba.columns if "CNPJ" in normalizar_texto(c) or "CPF" in normalizar_texto(c)), None)
        col_ger = next((c for c in df_aba.columns if normalizar_texto(c) in {"GERENCIA", "COD GERENTE", "GERENTE"}), None)
        col_eq = next((c for c in df_aba.columns if normalizar_texto(c) in {"EQUIPE", "SUP CODIGO", "SUPERVISOR"}), None)
        col_cod_vend = next((c for c in df_aba.columns if normalizar_texto(c) in {"COD VEND", "CODIGO VENDEDOR", "COD VENDEDOR"}), None)
        col_vend = next((c for c in df_aba.columns if normalizar_texto(c) in {"VENDEDOR", "NOME VENDEDOR"}), None)
        col_cod_cli = next((c for c in df_aba.columns if normalizar_texto(c) in {"COD CLIEN", "CODIGO CLIENTE", "COD CLIENTE"}), None)
        col_cli = next((c for c in df_aba.columns if normalizar_texto(c) in {"CLIENTE", "NOME", "RAZAO SOCIAL"}), None)

        if not col_cnpj:
            continue

        for _, r in df_aba.iterrows():
            cnpj = limpar_cnpj(r.get(col_cnpj, ""))
            if not cnpj:
                continue
            registros.append({
                "CNPJ": cnpj,
                "Gerencia": str(r.get(col_ger, "")).strip() if col_ger and pd.notna(r.get(col_ger)) else "",
                "Equipe": str(r.get(col_eq, "")).strip() if col_eq and pd.notna(r.get(col_eq)) else "",
                "Cod Vend": normalizar_codigo(r.get(col_cod_vend, "")) if col_cod_vend else "",
                "Vendedor": str(r.get(col_vend, "")).strip() if col_vend and pd.notna(r.get(col_vend)) else "",
                "Cod Clien": normalizar_codigo(r.get(col_cod_cli, "")) if col_cod_cli else "",
                "Cliente": str(r.get(col_cli, "")).strip() if col_cli and pd.notna(r.get(col_cli)) else "",
            })

    if not registros:
        return pd.DataFrame(columns=["CNPJ", "Gerencia", "Equipe", "Cod Vend", "Vendedor", "Cod Clien", "Cliente"])
    return pd.DataFrame(registros).drop_duplicates().reset_index(drop=True)

def carregar_produtos_industria(pasta_bi):
    arquivos = listar_arquivos_visiveis(pasta_bi, excluir_saida=True)
    registros = []
    for arq in arquivos:
        if not arq.lower().endswith((".xlsx", ".xls", ".xlsm")):
            continue
        try:
            xl = pd.ExcelFile(arq)
        except Exception:
            continue
        aba_alvo = next((nome_aba for nome_aba in xl.sheet_names if normalizar_texto(nome_aba) == "PRODUTOS INDUSTRIA"), None)
        if not aba_alvo:
            continue

        df_raw = pd.read_excel(arq, sheet_name=aba_alvo, header=None, dtype=str)
        header_idx = next((idx for idx, row in df_raw.iterrows() if "CODIGO PRODUTO" in {normalizar_texto(v) for v in row if pd.notna(v)}), None)
        if header_idx is None:
            continue

        cabecalho = tornar_colunas_unicas(df_raw.iloc[header_idx].tolist())
        df_aba = df_raw.iloc[header_idx + 1:].copy().reset_index(drop=True)
        df_aba.columns = cabecalho

        col_cod = next((c for c in df_aba.columns if normalizar_texto(c) == "CODIGO PRODUTO"), None)
        col_prod = next((c for c in df_aba.columns if normalizar_texto(c) == "PRODUTO"), None)
        col_desc = next((c for c in df_aba.columns if normalizar_texto(c) in {"DESCRICAO NF", "PRODUTO NF", "DESC NF"}), None)
        if not col_cod:
            continue

        for _, r in df_aba.iterrows():
            cod = normalizar_codigo(r.get(col_cod, ""))
            prod = str(r.get(col_prod, "")).strip() if col_prod and pd.notna(r.get(col_prod)) else ""
            desc = str(r.get(col_desc, "")).strip() if col_desc and pd.notna(r.get(col_desc)) else ""
            if cod and (prod or desc):
                registros.append({"Código Produto": cod, "Produto": prod, "Descrição NF": desc})

    if not registros:
        return pd.DataFrame(columns=["Código Produto", "Produto", "Descrição NF"])
    return pd.DataFrame(registros).drop_duplicates().reset_index(drop=True)

# ==============================================================================
# 4. LEITURA E TRATAMENTO DA PASTA 'AppFotos'
# ==============================================================================
def carregar_appfotos(pasta):
    arquivos = listar_arquivos_visiveis(pasta, excluir_saida=True)
    if not arquivos:
        raise ValueError(f"Nenhum arquivo encontrado na pasta: {pasta}")
    dfs = []
    for arq in arquivos:
        if arq.lower().endswith(".csv"):
            df_raw = pd.read_csv(arq, sep=None, engine="python", dtype=str)
        else:
            df_raw = pd.read_excel(arq, dtype=str)
        df_raw.columns = tornar_colunas_unicas(df_raw.columns.tolist())
        dfs.append(df_raw)

    df_im = pd.concat(dfs, ignore_index=True)
    df_im["CNPJ"] = df_im["CNPJ"].apply(limpar_cnpj)
    df_im = df_im[df_im["CNPJ"] != ""].copy()
    if "Identificador" in df_im.columns:
        df_im["Identificador"] = pd.to_numeric(df_im["Identificador"], errors="coerce").astype("Int64")
    for col in ["Material", "Localização", "status"]:
        if col in df_im.columns:
            df_im[col] = df_im[col].fillna("").astype(str).str.strip()
    if "Data de Captura" in df_im.columns:
        df_im["Data de Captura"] = pd.to_datetime(df_im["Data de Captura"], dayfirst=True, errors="coerce")
        df_im = df_im[df_im["Data de Captura"] >= DATA_CORTE_APPFOTOS].copy()
    return df_im.reset_index(drop=True)

# ==============================================================================
# 5. BUSCA EM 'Produtos Industria' + REGRA DE COMPATIBILIDADE > 80%
# ==============================================================================
def buscar_variacoes_produtos_industria(prod, lista_cods, df_prod_ind):
    if df_prod_ind is None or df_prod_ind.empty or not lista_cods:
        return []
    prod_norm = normalizar_texto(prod)
    encontrados = set()
    for _, r in df_prod_ind.iterrows():
        cod_pf = normalizar_codigo(r.get("Código Produto", ""))
        if not cod_pf or cod_pf not in lista_cods:
            continue
        for txt in [str(r.get("Produto", "")).strip(), str(r.get("Descrição NF", "")).strip()]:
            if not txt:
                continue
            txt_norm = normalizar_texto(txt)
            if txt_norm and txt_norm != prod_norm:
                if similaridade_sequencial(prod_norm, txt_norm) >= 0.70 or prod_norm in txt_norm or txt_norm in prod_norm:
                    encontrados.add(txt)
    return sorted(encontrados)

def calcular_compatibilidade_material(textos_referencia, material_im):
    mat_norm = normalizar_texto(material_im)
    tokens_im = extrair_tokens_relevantes(mat_norm)
    if not tokens_im:
        return 0.0
    tokens_ref = set()
    for t in textos_referencia:
        tokens_ref.update(extrair_tokens_relevantes(normalizar_texto(t)))

    eh_hlw_ref = "HLW" in tokens_ref or "HALLOWEEN" in tokens_ref
    eh_ddc_ref = "DDC" in tokens_ref or "DIA" in tokens_ref
    eh_hlw_im = "HLW" in tokens_im or "HALLOWEEN" in tokens_im
    eh_ddc_im = "DDC" in tokens_im or "DIA" in tokens_im

    if eh_hlw_ref and not eh_ddc_ref and eh_ddc_im and not eh_hlw_im:
        return 0.0
    if eh_ddc_ref and not eh_hlw_ref and eh_hlw_im and not eh_ddc_im:
        return 0.0
    if {"DUPLA", "FACE"}.issubset(tokens_ref) and not {"DUPLA", "FACE"}.issubset(tokens_im):
        return 0.0

    inter = tokens_ref.intersection(tokens_im)
    cobertura = len(inter) / max(len(tokens_im), 1)
    melhor_ratio = max((similaridade_sequencial(normalizar_texto(t), mat_norm) for t in textos_referencia if t), default=0.0)
    return round(cobertura * 0.75 + melhor_ratio * 0.25, 4)

def construir_mapa_de_para(df_bi, df_im, df_prod_ind=None):
    df_prod_cod = df_bi[["Código Produto", "Produto"]].copy()
    df_prod_cod["Cod_Norm"] = df_prod_cod["Código Produto"].apply(normalizar_codigo)
    df_prod_cod["Prod_Limpo"] = df_prod_cod["Produto"].fillna("").astype(str).str.strip()

    codigos_por_produto = (
        df_prod_cod[df_prod_cod["Prod_Limpo"] != ""]
        .groupby("Prod_Limpo")["Cod_Norm"]
        .apply(lambda s: " | ".join(sorted({c for c in s if c})))
        .to_dict()
    )

    produtos_bi = sorted(codigos_por_produto.keys())
    materiais_im = sorted([m for m in df_im["Material"].dropna().unique() if str(m).strip() != ""])
    codigos_im_por_material = {}
    if "Identificador" in df_im.columns:
        df_im_temp = df_im.copy()
        df_im_temp["Id_Norm"] = df_im_temp["Identificador"].apply(normalizar_codigo)
        codigos_im_por_material = df_im_temp.groupby("Material")["Id_Norm"].apply(lambda s: {c for c in s if c}).to_dict()

    mapa_manual_norm = {
        (normalizar_codigo(k) if normalizar_codigo(k).isdigit() else normalizar_texto(k)): list(v)
        for k, v in DE_PARA_MANUAL.items()
    }

    linhas, mapa_esperados = [], {}

    for prod in produtos_bi:
        prod_norm = normalizar_texto(prod)
        cod_str = codigos_por_produto.get(prod, "")
        lista_cods = {c.strip() for c in cod_str.split("|") if c.strip()}

        if classificar_item_nao_considerado(prod) is not None:
            mapa_esperados[prod_norm] = set()
            continue

        variacoes_extras = buscar_variacoes_produtos_industria(prod, lista_cods, df_prod_ind)
        match_manual = next((mapa_manual_norm[c] for c in lista_cods if c in mapa_manual_norm), mapa_manual_norm.get(prod_norm))
        textos_ref = [prod] + variacoes_extras
        pontuados = [(calcular_compatibilidade_material(textos_ref, mat), mat) for mat in materiais_im]
        melhor_compat = max((sc for sc, _ in pontuados), default=0.0)

        if match_manual is not None:
            lista_mats = match_manual
            mapa_esperados[prod_norm] = set(lista_mats)
            tipo_match = "Manual (definido pelo usuário)"
            mats_str = " | ".join(lista_mats)
            material_considerado = lista_mats[0] if lista_mats else "Necessário intervenção manual"
        else:
            aprovados = sorted([(sc, mat) for sc, mat in pontuados if sc > LIMIAR_COMPATIBILIDADE], key=lambda x: (-x[0], x[1]))
            if aprovados:
                lista_mats = [mat for _, mat in aprovados]
                mapa_esperados[prod_norm] = set(lista_mats)
                tipo_match = "Automático (>80% BI + Produtos Industria)" if variacoes_extras else "Automático (>80% compatibilidade)"
                mats_str = " | ".join(lista_mats)
                material_considerado = lista_mats[0]
            else:
                lista_mats = []
                mapa_esperados[prod_norm] = set()
                tipo_match, mats_str, material_considerado = "Necessário intervenção manual", "Necessário intervenção manual", "Necessário intervenção manual"

        cods_im_reunidos = sorted({cod_im for m in lista_mats for cod_im in codigos_im_por_material.get(m, set())})
        linhas.append({
            "Código Produto": cod_str,
            "Produto (BI)": prod,
            "Variações (Produtos Industria)": " | ".join(variacoes_extras),
            "Material (AppFotos)": mats_str,
            "Material_Considerado": material_considerado,
            "Identificador (AppFotos)": " | ".join(cods_im_reunidos),
            "Tipo_Mapeamento": tipo_match,
            "Compatibilidade_Max": melhor_compat,
        })
    return pd.DataFrame(linhas), mapa_esperados

# ==============================================================================
# 6. CRUZAMENTO COM 'Base Clientes' COMO BASE PRINCIPAL E DESEMPATE
# ==============================================================================
def montar_mapa_base_clientes(df_base_clientes):
    mapa = {}
    if df_base_clientes is None or df_base_clientes.empty:
        return mapa
    for cnpj, grp in df_base_clientes.groupby("CNPJ"):
        if not cnpj:
            continue
        candidatos = []
        for _, r in grp.iterrows():
            candidatos.append({
                "CNPJ": cnpj,
                "Gerencia": str(r.get("Gerencia", "")).strip(),
                "Equipe": str(r.get("Equipe", "")).strip(),
                "Cod Vend": normalizar_codigo(r.get("Cod Vend", "")),
                "Vendedor": str(r.get("Vendedor", "")).strip(),
                "Cod Clien": normalizar_codigo(r.get("Cod Clien", "")),
                "Cliente": str(r.get("Cliente", "")).strip(),
            })
        mapa[cnpj] = escolher_melhor_registro_cliente(candidatos)
    return mapa

def cruzar_bases(df_bi, df_im, df_prod_ind=None, df_base_clientes=None):
    mapa_bc = montar_mapa_base_clientes(df_base_clientes)

    # -------------------------------------------------------------
    # EXPANSÃO DE PEDIDOS FIXOS (Overrides manuais solicitados)
    # -------------------------------------------------------------
    # Pedidos faturados num CNPJ "guarda-chuva" que, na prática, foram entregues em várias lojas
    REGRAS_PEDIDO = {
        "900001": [
            {"Cod Cliente": "1003", "Qtd": 2},
            {"Cod Cliente": "1004", "Qtd": 1},
            {"Cod Cliente": "1005", "Qtd": 1},
        ]
    }

    mapa_codcli_cnpj = {}
    if df_base_clientes is not None and not df_base_clientes.empty:
        for _, r in df_base_clientes.iterrows():
            cod = normalizar_codigo(r.get("Cod Clien", ""))
            cnpj = limpar_cnpj(r.get("CNPJ", ""))
            if cod and cnpj:
                mapa_codcli_cnpj[cod] = cnpj

    if "Pedido" in df_bi.columns:
        linhas_expandidas = []
        indices_para_remover = []
        for idx, row in df_bi.iterrows():
            pedido = normalizar_codigo(row["Pedido"])
            if pedido in REGRAS_PEDIDO:
                indices_para_remover.append(idx)
                for regra in REGRAS_PEDIDO[pedido]:
                    nova_linha = row.copy()
                    cod_cli = str(regra["Cod Cliente"])
                    nova_linha["Código Cliente"] = int(cod_cli) if cod_cli.isdigit() else cod_cli
                    nova_linha["Fat Qtd UN Est"] = int(regra["Qtd"])

                    if cod_cli in mapa_codcli_cnpj:
                        nova_linha["CNPJ CPF"] = mapa_codcli_cnpj[cod_cli]
                    linhas_expandidas.append(nova_linha)

        if indices_para_remover:
            df_bi = df_bi.drop(indices_para_remover)
            if linhas_expandidas:
                df_extras = pd.DataFrame(linhas_expandidas)
                df_bi = pd.concat([df_bi, df_extras], ignore_index=True)
            df_bi = df_bi.reset_index(drop=True)

    # Aplica SEMPRE os dados da Base Clientes e travas manuais ao CNPJ (para BI)
    if "CNPJ CPF" in df_bi.columns:
        for idx, row in df_bi.iterrows():
            cnpj = row["CNPJ CPF"]
            reg = mapa_bc.get(cnpj)
            if reg:
                if reg.get("Cod Vend"): df_bi.at[idx, "Código Vendedor"] = reg["Cod Vend"]
                if reg.get("Vendedor"): df_bi.at[idx, "Vendedor"] = reg["Vendedor"]
                if reg.get("Equipe"): df_bi.at[idx, "Sup Código"] = reg["Equipe"]
                if reg.get("Gerencia"): df_bi.at[idx, "Cod Gerente"] = reg["Gerencia"]
                if reg.get("Cliente"): df_bi.at[idx, "Nome"] = reg["Cliente"]
                if reg.get("Cod Clien") and str(reg["Cod Clien"]).isdigit(): df_bi.at[idx, "Código Cliente"] = int(reg["Cod Clien"])

            # Regra Fixa de CNPJ
            if cnpj in CNPJS_FIXOS:
                if "Cod Vend" in CNPJS_FIXOS[cnpj]: df_bi.at[idx, "Código Vendedor"] = CNPJS_FIXOS[cnpj]["Cod Vend"]
                if "Vendedor" in CNPJS_FIXOS[cnpj]: df_bi.at[idx, "Vendedor"] = CNPJS_FIXOS[cnpj]["Vendedor"]

            # Assinalar se possui Promotor baseado na coluna Grupo de Destaque
            grupo = str(row.get("Grupo de Destaque", "")).strip().upper()
            df_bi.at[idx, "Possui Promotor"] = "Sim" if grupo == "PROMOTORES - ROTEIRO" else "Não"

    df_im["Cliente (Base Clientes)"] = df_im["CNPJ"].map(lambda c: mapa_bc.get(c, {}).get("Cliente") or "Não encontrado na Base Clientes")
    df_im["Cod Vend (Base Clientes)"] = df_im["CNPJ"].map(lambda c: CNPJS_FIXOS[c]["Cod Vend"] if c in CNPJS_FIXOS else mapa_bc.get(c, {}).get("Cod Vend", ""))
    df_im["Vendedor (Base Clientes)"] = df_im["CNPJ"].map(lambda c: CNPJS_FIXOS[c]["Vendedor"] if c in CNPJS_FIXOS else mapa_bc.get(c, {}).get("Vendedor", ""))
    df_im["Equipe (Base Clientes)"] = df_im["CNPJ"].map(lambda c: mapa_bc.get(c, {}).get("Equipe", ""))
    df_im["Gerencia (Base Clientes)"] = df_im["CNPJ"].map(lambda c: mapa_bc.get(c, {}).get("Gerencia", ""))
    df_im["Status Base"] = "Escaneado"

    df_de_para, mapa_esperados = construir_mapa_de_para(df_bi, df_im, df_prod_ind=df_prod_ind)
    mapa_considerado = df_de_para.set_index("Produto (BI)")["Material_Considerado"].to_dict()

    im_por_cnpj = df_im.groupby("CNPJ").agg(
        Qtd_Capturas=("CNPJ", "count"),
        Ultima_Captura=("Data de Captura", "max"),
        Primeira_Captura=("Data de Captura", "min"),
        Materiais_AppFotos=("Material", lambda x: " | ".join(sorted(set(m for m in x if m)))),
        _Lista_Materiais=("Material", lambda x: set(m for m in x if m)),
        Status_AppFotos=("status", lambda x: " | ".join(sorted(set(s for s in x if s)))),
    ).reset_index()

    df_bi_cruzado = df_bi.merge(im_por_cnpj, left_on="CNPJ CPF", right_on="CNPJ", how="left").drop(columns=["CNPJ"])

    cnpjs_na_bi = set(df_bi_cruzado["CNPJ CPF"].dropna().astype(str))
    cnpjs_apenas_im = [c for c in im_por_cnpj["CNPJ"].dropna().astype(str) if c and c not in cnpjs_na_bi]

    if cnpjs_apenas_im:
        linhas_extras = []
        for cnpj in cnpjs_apenas_im:
            row_im = im_por_cnpj[im_por_cnpj["CNPJ"] == cnpj].iloc[0]
            reg = mapa_bc.get(cnpj, {})
            cod_cli_num = int(reg.get("Cod Clien")) if normalizar_codigo(reg.get("Cod Clien", "")).isdigit() else pd.NA

            cod_vend_ext = CNPJS_FIXOS[cnpj]["Cod Vend"] if cnpj in CNPJS_FIXOS else reg.get("Cod Vend", "")
            vend_ext = CNPJS_FIXOS[cnpj]["Vendedor"] if cnpj in CNPJS_FIXOS else reg.get("Vendedor", "")

            linhas_extras.append({
                "Código Vendedor": cod_vend_ext,
                "Vendedor": vend_ext,
                "Sup Código": reg.get("Equipe", ""),
                "Cod Gerente": reg.get("Gerencia", ""),
                "CNPJ CPF": cnpj,
                "Pedido": PEDIDO_NAO_ENCONTRADO,
                "Código Cliente": cod_cli_num,
                "Nome": reg.get("Cliente") or "Cliente não encontrado na Base Clientes",
                "Data Pedido": pd.NaT,
                "Data Faturamento": pd.NaT,
                "Etapa do Pedido": "",
                "Data Entrega": pd.NaT,
                "Tipo Pedido": "CAPTURA APPFOTOS SEM PEDIDO",
                "Código Produto": pd.NA,
                "Produto": row_im["Materiais_AppFotos"],
                "Grupo de Destaque": "",
                "Possui Promotor": "Não",
                "Fat Qtd UN Est": pd.NA,
                "Qtd_Capturas": row_im["Qtd_Capturas"],
                "Ultima_Captura": row_im["Ultima_Captura"],
                "Primeira_Captura": row_im["Primeira_Captura"],
                "Materiais_AppFotos": row_im["Materiais_AppFotos"],
                "_Lista_Materiais": row_im["_Lista_Materiais"],
                "Status_AppFotos": row_im["Status_AppFotos"],
                "Motivo_Nao_Considerado": None,
                "Status Rastreio": "Escaneado",
                "Materiais_Compativeis_AppFotos": row_im["Materiais_AppFotos"],
                "Material_Considerado": row_im["Materiais_AppFotos"].split(" | ")[0] if row_im["Materiais_AppFotos"] else "",
            })

        df_extras = pd.DataFrame(linhas_extras)
        df_bi_cruzado = pd.concat([df_bi_cruzado, df_extras], ignore_index=True)

    df_bi_cruzado["Pedido"] = df_bi_cruzado["Pedido"].apply(
        lambda v: PEDIDO_NAO_ENCONTRADO if pd.isna(v) or str(v).strip() == "" else v
    )

    df_bi_cruzado["Motivo_Nao_Considerado"] = df_bi_cruzado["Produto"].apply(classificar_item_nao_considerado)
    eh_nao_considerado = df_bi_cruzado["Motivo_Nao_Considerado"].notna()

    def avaliar_linha(row):
        mat_cons = mapa_considerado.get(row["Produto"], "Necessário intervenção manual")
        if pd.notna(row["Motivo_Nao_Considerado"]):
            return "Não considerado", "", ""

        if pd.isna(row["Qtd_Capturas"]) or row["Qtd_Capturas"] == 0:
            return "Faltante", "", mat_cons

        if pd.notna(row["Data Pedido"]) and pd.notna(row["Ultima_Captura"]):
            if row["Ultima_Captura"].normalize() < row["Data Pedido"].normalize():
                return "Faltante (Captura Anterior ao Pedido)", "", mat_cons

        prod_norm = normalizar_texto(row["Produto"])
        esperados = mapa_esperados.get(prod_norm, set())
        capturados = row["_Lista_Materiais"] if isinstance(row["_Lista_Materiais"], set) else set()

        if esperados:
            compativeis = sorted(esperados.intersection(capturados))
            if compativeis:
                cons_efetivo = compativeis[0] if not mat_cons or mat_cons not in compativeis else mat_cons
                return "Escaneado", " | ".join(compativeis), cons_efetivo
            return "Faltante (Material Divergente)", "", mat_cons

        if str(row.get("Pedido", "")) == PEDIDO_NAO_ENCONTRADO and capturados:
            prim = sorted(capturados)[0]
            return "Escaneado", " | ".join(sorted(capturados)), prim

        return "Faltante (Necessário intervenção manual)", "", "Necessário intervenção manual"

    avaliacoes = df_bi_cruzado.apply(avaliar_linha, axis=1)
    df_bi_cruzado["Status Rastreio"] = [a[0] for a in avaliacoes]
    df_bi_cruzado["Materiais_Compativeis_AppFotos"] = [a[1] for a in avaliacoes]
    df_bi_cruzado["Material_Considerado"] = [a[2] for a in avaliacoes]
    df_bi_cruzado["Qtd_Capturas"] = df_bi_cruzado["Qtd_Capturas"].fillna(0).astype(int)
    df_bi_cruzado["Materiais_AppFotos"] = df_bi_cruzado["Materiais_AppFotos"].fillna("")
    df_bi_cruzado["Status_AppFotos"] = df_bi_cruzado["Status_AppFotos"].fillna("")
    df_bi_cruzado = df_bi_cruzado.drop(columns=["_Lista_Materiais"])

    colunas_padrao_resumo = [
        "Código Vendedor", "Vendedor", "Sup Código", "Cod Gerente", "Código Cliente",
        "Nome", "CNPJ CPF", "Possui Promotor", "Pedido", "Data Pedido", "Data Entrega", "Código Produto",
        "Produto", "Material_Considerado", "Fat Qtd UN Est", "Status Rastreio",
    ]

    df_nao_escaneados = df_bi_cruzado[(~eh_nao_considerado) & (df_bi_cruzado["Status Rastreio"] != "Escaneado")].copy()
    cols_faltantes = [c for c in colunas_padrao_resumo if c in df_nao_escaneados.columns]
    df_resumo = df_nao_escaneados[cols_faltantes].sort_values(by=["Vendedor", "Nome", "Data Pedido"], ascending=[True, True, False]).reset_index(drop=True)

    df_nao_considerados = df_bi_cruzado[eh_nao_considerado].copy()
    cols_nao_cons = [c for c in colunas_padrao_resumo if c in df_nao_considerados.columns] + ["Motivo_Nao_Considerado"]
    df_nao_considerados = df_nao_considerados[cols_nao_cons].sort_values(by=["Vendedor", "Nome", "Produto"], ascending=[True, True, True]).reset_index(drop=True)

    return df_bi_cruzado, df_im, df_resumo, df_nao_considerados, df_de_para

# ==============================================================================
# 7. EXPORTAÇÃO E FORMATAÇÃO PROFISSIONAL EM EXCEL
# ==============================================================================
def formatar_planilha(writer, df, nome_aba, col_status=None):
    ws = writer.sheets[nome_aba]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    borda_fina = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    fill_ok = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    font_ok = Font(name="Calibri", size=11, bold=True, color="006100")
    fill_erro = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    font_erro = Font(name="Calibri", size=11, bold=True, color="9C0006")
    fill_neutro = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")
    font_neutro = Font(name="Calibri", size=11, bold=True, color="44546A")

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = borda_fina
    ws.row_dimensions[1].height = 26

    idx_status = None
    if col_status and col_status in df.columns:
        idx_status = list(df.columns).index(col_status) + 1

    for row_idx in range(2, ws.max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = borda_fina
            if row_idx % 2 == 0:
                cell.fill = zebra_fill

            col_name = df.columns[col_idx - 1]
            if "Data" in col_name and "Captura" not in col_name:
                cell.number_format = "dd/mm/yyyy"
            elif "Captura" in col_name:
                cell.number_format = "dd/mm/yyyy hh:mm"
            elif "CNPJ" in col_name:
                cell.number_format = "@"
            elif col_name == "Compatibilidade_Max":
                cell.number_format = "0.0%"

            if idx_status and col_idx == idx_status:
                val = str(cell.value or "")
                if val == "Escaneado":
                    cell.fill = fill_ok
                    cell.font = font_ok
                elif "Faltante" in val:
                    cell.fill = fill_erro
                    cell.font = font_erro
                elif "Não considerado" in val:
                    cell.fill = fill_neutro
                    cell.font = font_neutro

    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = len(str(col_name))
        if not df.empty:
            for val in df[col_name].dropna().astype(str).head(200):
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 62)


# ==============================================================================
# 8. ETAPA 2 - PROCESSAMENTO E GERAÇÃO DO RELATÓRIO
# ==============================================================================
def processar_rastreio():
    arquivos_entrada = (
        listar_arquivos_visiveis(PASTA_BI, excluir_saida=True)
        + listar_arquivos_visiveis(PASTA_APPFOTOS, excluir_saida=True)
    )
    fechar_arquivos_excel_abertos(arquivos_entrada + [ARQUIVO_SAIDA])

    print("Lendo arquivos da pasta BI...")
    df_bi = carregar_bi(PASTA_BI)
    df_base_clientes = carregar_base_clientes(PASTA_BI)
    if not df_base_clientes.empty:
        print(f"Aba 'Base Clientes' carregada com {len(df_base_clientes)} registro(s).")

    df_prod_ind = carregar_produtos_industria(PASTA_BI)
    if not df_prod_ind.empty:
        print(f"Aba 'Produtos Industria' carregada com {len(df_prod_ind)} registro(s) de apoio.")

    print("Lendo arquivos da pasta AppFotos (2026 em diante)...")
    df_im = carregar_appfotos(PASTA_APPFOTOS)

    print("Cruzando bases (Base Clientes + CNPJ + Data + De-Para > 80%)...")
    df_bi_final, df_im_final, df_resumo, df_nao_considerados, df_de_para = cruzar_bases(
        df_bi,
        df_im,
        df_prod_ind=df_prod_ind,
        df_base_clientes=df_base_clientes,
    )

    df_bi_validos = df_bi_final[df_bi_final["Status Rastreio"] != "Não considerado"].copy()

    resumo_vendedor = (
        df_bi_validos.groupby(["Código Vendedor", "Vendedor", "Sup Código", "Cod Gerente"], dropna=False)
        .agg(
            Total_Pedidos=("Pedido", "count"),
            Qtd_Displays_Faturados=("Fat Qtd UN Est", "sum"),
            Escaneados=("Status Rastreio", lambda s: (s == "Escaneado").sum()),
            Nao_Escaneados=("Status Rastreio", lambda s: (s != "Escaneado").sum()),
        )
        .reset_index()
    )
    resumo_vendedor["%Escaneados"] = np.where(
        resumo_vendedor["Total_Pedidos"] > 0,
        (resumo_vendedor["Escaneados"] / resumo_vendedor["Total_Pedidos"]).round(4),
        0.0
    )

    df_sem_pendencias = resumo_vendedor[resumo_vendedor["Nao_Escaneados"] == 0].sort_values(
        by=["Vendedor"], ascending=True
    ).reset_index(drop=True)

    fechar_arquivos_excel_abertos([ARQUIVO_SAIDA])

    with pd.ExcelWriter(ARQUIVO_SAIDA, engine="openpyxl") as writer:
        df_resumo.to_excel(writer, sheet_name="Resumo Faltantes", index=False)
        df_sem_pendencias.to_excel(writer, sheet_name="Sem Pendências", index=False)
        df_nao_considerados.to_excel(writer, sheet_name="Não considerados", index=False)
        resumo_vendedor.to_excel(writer, sheet_name="Resumo por Vendedor", index=False)
        df_de_para.to_excel(writer, sheet_name="De-Para Produtos", index=False)
        df_bi_final.to_excel(writer, sheet_name="BI", index=False)
        df_im_final.to_excel(writer, sheet_name="AppFotos", index=False)

        formatar_planilha(writer, df_resumo, "Resumo Faltantes", col_status="Status Rastreio")
        formatar_planilha(writer, df_sem_pendencias, "Sem Pendências")
        formatar_planilha(writer, df_nao_considerados, "Não considerados", col_status="Status Rastreio")
        formatar_planilha(writer, resumo_vendedor, "Resumo por Vendedor")
        formatar_planilha(writer, df_de_para, "De-Para Produtos")
        formatar_planilha(writer, df_bi_final, "BI", col_status="Status Rastreio")
        formatar_planilha(writer, df_im_final, "AppFotos", col_status="Status Base")

        ws_vend = writer.sheets["Resumo por Vendedor"]
        col_pct = list(resumo_vendedor.columns).index("%Escaneados") + 1
        for r in range(2, ws_vend.max_row + 1):
            ws_vend.cell(row=r, column=col_pct).number_format = "0.0%"

        ws_sem_pend = writer.sheets["Sem Pendências"]
        col_pct_sp = list(df_sem_pendencias.columns).index("%Escaneados") + 1
        for r in range(2, ws_sem_pend.max_row + 1):
            ws_sem_pend.cell(row=r, column=col_pct_sp).number_format = "0.0%"

    total_bi = len(df_bi_final)
    nao_cons = len(df_nao_considerados)
    escaneados = (df_bi_final["Status Rastreio"] == "Escaneado").sum()
    faltantes = len(df_resumo)

    print("\nProcessamento concluído com sucesso!")
    print(f"Arquivo salvo em: {ARQUIVO_SAIDA}")
    print(
        f"Total BI: {total_bi} | Escaneados: {escaneados} | "
        f"Faltantes: {faltantes} | Não considerados: {nao_cons} | "
        f"Vendedores sem pendências: {len(df_sem_pendencias)}"
    )

    if os.name == "nt" and os.path.exists(ARQUIVO_SAIDA):
        os.startfile(ARQUIVO_SAIDA)


# ==============================================================================
# 9. EXECUÇÃO
#    Na versão original, uma etapa anterior baixava o relatório do aplicativo de fotos com Playwright.
#    Nesta versão de portfólio esse robô foi retirado: o relatório é lido da pasta "AppFotos".
# ==============================================================================
def main():
    print("=" * 70)
    print("Processamento e geração do acompanhamento")
    print("=" * 70)
    processar_rastreio()


if __name__ == "__main__":
    main()
