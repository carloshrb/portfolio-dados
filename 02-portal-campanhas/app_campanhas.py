import base64
import difflib
import glob
import hashlib
import html
import io
import json
import math
import os
import pickle
import re
import unicodedata
from datetime import date, datetime, timedelta

import openpyxl
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from fpdf import FPDF  # pip install fpdf2
from jinja2 import Template
from PIL import Image
from pptx import Presentation  # pip install python-pptx
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from st_aggrid import AgGrid, GridOptionsBuilder, GridUpdateMode, JsCode  # pip install streamlit-aggrid

try:
    import pythoncom
    import win32com.client as win32  # pip install pywin32
    OUTLOOK_DISPONIVEL = True
except ImportError:
    OUTLOOK_DISPONIVEL = False

# ==============================================================================
# CONFIGURAÇÕES GERAIS E CAMINHOS
# ==============================================================================
st.set_page_config(layout="wide", page_title="Portal de Campanhas - Trade")

# Versão de portfólio: lê a pasta dados_exemplo ao lado deste arquivo (gerada por gerar_dados_exemplo.py).
# Para usar outras pastas, defina as variáveis de ambiente PORTAL_PASTA_CAMPANHAS e PORTAL_BANCO_VENDEDORES.
_PASTA_APP = os.path.dirname(os.path.abspath(__file__))
CAMINHO_PASTA = os.environ.get("PORTAL_PASTA_CAMPANHAS",
                               os.path.join(_PASTA_APP, "dados_exemplo", "Campanhas Trade - mês atual"))
CAMINHO_BANCO = os.environ.get("PORTAL_BANCO_VENDEDORES",
                               os.path.join(_PASTA_APP, "dados_exemplo", "Arquivos Base", "Banco Vendedores.xlsx"))

# Demonstração online (ex.: Streamlit Community Cloud): se as planilhas de exemplo ainda não existem,
# gera na primeira execução. Fora da demonstração, com pastas próprias, nada é gerado.
_VERSAO_DADOS_DEMO = "3"  # suba este número quando o gerador mudar, para a demo recriar as planilhas
_MARCA_DEMO = os.path.join(_PASTA_APP, "dados_exemplo", ".versao")
if "PORTAL_PASTA_CAMPANHAS" not in os.environ:
    try:
        _versao_atual = open(_MARCA_DEMO, encoding="utf-8").read().strip()
    except OSError:
        _versao_atual = ""
    if _versao_atual != _VERSAO_DADOS_DEMO or not os.path.exists(CAMINHO_BANCO):
        import shutil
        import gerar_dados_exemplo
        shutil.rmtree(os.path.join(_PASTA_APP, "dados_exemplo"), ignore_errors=True)
        gerar_dados_exemplo.main()
        with open(_MARCA_DEMO, "w", encoding="utf-8") as _f:
            _f.write(_VERSAO_DADOS_DEMO)

# ==============================================================================
# CONFIGURAÇÃO DE TOKENS DE IA (OPCIONAL — PREENCHA APENAS SE QUISER USAR LLM)
# - Se todas as chaves ficarem vazias (""), o sistema usa os insights padronizados.
# - Quando uma chave estiver preenchida, a IA gera insights APENAS para Gerentes
#   e Supervisores, analisando exclusivamente os dados do arquivo gerado para eles.
# ==============================================================================
CONFIG_TOKENS_IA = {
    "PROVEDOR_PREFERENCIAL": "AUTO",
    # As chaves são lidas de variáveis de ambiente do Windows (não deixe chave escrita no código).
    "GEMINI_API_KEY": os.environ.get("GEMINI_API_KEY", ""),
    "GEMINI_MODEL": "gemini-3.5-flash-lite",
    "OPENAI_API_KEY": os.environ.get("OPENAI_API_KEY", ""),
    "OPENAI_MODEL": "gpt-4o-mini",
    "CLAUDE_API_KEY": os.environ.get("CLAUDE_API_KEY", ""),
    "CLAUDE_MODEL": "claude-sonnet-5-5",
}

PALAVRAS_CHAVE_ANCORA = ["COD", "VENDEDOR", "EQUIPE", "CATEGORIA", "CATEG", "GERENCIA", "RANK"]

CATEGORIAS_GESTAO = {
    "GERENTE",
    "GERENCIA",
    "SUPERVISOR",
    "SUPERVISAO",
    "COORDENADOR",
    "COORDENACAO",
    "INTERNO",
    "COMPRAS",
}

# Regras unificadas de Memória no %APPDATA%
PASTA_APPDATA = os.path.join(
    os.environ.get("APPDATA", os.path.expanduser("~")),
    # Na demonstração, cada versão dos dados de exemplo tem configurações e caches próprios
    "PortalCampanhasTrade" if "PORTAL_PASTA_CAMPANHAS" in os.environ else f"PortalCampanhasTrade_demo_v{_VERSAO_DADOS_DEMO}",
)
ARQUIVO_PREFERENCIAS = os.path.join(PASTA_APPDATA, "preferencias_trade.json")
LIMIAR_SUGESTAO = 3          # 3x -> passa a figurar nas sugestões recomendadas
LIMIAR_AUTOPREENCHIMENTO = 4 # >= 4x -> autopreenche no ciclo atual

# ==============================================================================
# MATRIZ DE PRÉ-DEFINIÇÃO: GERÊNCIAS POR INDÚSTRIA (FÁCIL MANUTENÇÃO)
# ==============================================================================
GERENCIAS_POR_INDUSTRIA = {
    "GER MANAUS": ["Industria A", "Industria B", "Industria C", "Industria D"],
    "GER SAO PAULO": ["Industria A", "Industria B", "Industria C", "Industria E", "Industria F"],
    "GER RECIFE": ["Industria A", "Industria B", "Industria D", "Industria E"],
    "GER PORTO ALEGRE": ["Industria A", "Industria C", "Industria D", "Industria F"],
    "GER FARMA BRASILIA": ["Industria G"],
    "GER DIGITAL": ["Industria A", "Industria G"],
}

TEMPLATE_CARD_HTML = """
<div style="border:2px solid {{ cor }}; border-radius:10px; overflow:hidden; margin-bottom:20px;
            font-family:Arial,sans-serif; background:#ffffff; max-width:1100px;">
  <div style="background-color:{{ cor }}; color:{{ cor_texto }}; padding:15px; text-align:center;">
    <h2 style="margin:0; font-size:20px;">Atualização: {{ titulo }}</h2>
    <p style="margin:5px 0 0 0; font-size:13px; color:{{ cor_texto }}; opacity: 0.9;">Acompanhamento de resultados &middot; {{ data }}</p>
  </div>
  {% if regras %}
  <div style="padding:12px 16px; background:#f8fafc; border-bottom:1px solid #e2e8f0;
              font-size:13px; color:#334155;">
    <strong>Regras da campanha</strong><br>{{ regras | replace('\n', '<br>') | safe }}
  </div>
  {% endif %}
  <div style="padding:0; overflow-x:auto;">
    {{ tabela_html | safe }}
  </div>
</div>
"""

# ==============================================================================
# LIMPEZA DE PREFIXOS DO BANCO DE VENDEDORES (EX: ACAPX.A01, CONS.KA., VAGO)
# ==============================================================================
# Prefixos de equipe sem ponto (ex.: INDPCE, INDPLA, INDPKA), aprendidos do Banco de Vendedores
PREFIXOS_NOME_BANCO = set()
PRIMEIROS_NOMES_COMUNS = {
    "MARIA", "ANA", "JOSE", "JOAO", "ANTONIO", "FRANCISCO", "CARLOS", "PAULO", "PEDRO", "LUCAS", "LUIZ", "LUIS",
    "MARCOS", "GABRIEL", "RAFAEL", "DANIEL", "MARCELO", "BRUNO", "EDUARDO", "FELIPE", "RODRIGO", "MANOEL", "FABIO",
    "ANDRE", "FERNANDO", "RICARDO", "THIAGO", "TIAGO", "DIEGO", "LEONARDO", "GUSTAVO", "JULIANA", "PATRICIA",
    "ALINE", "SANDRA", "CAMILA", "AMANDA", "BRUNA", "JESSICA", "LETICIA", "JULIA", "LUCIANA", "VANESSA", "MARCIA",
    "FERNANDA", "ADRIANA", "RENATA", "CARLA", "DANIELA", "ROBERTO", "ALEXANDRE", "SERGIO", "JORGE", "MARIO",
}


def aprender_prefixos_nome_banco(df_banco):
    """Um 1º termo é prefixo de equipe quando aparece em 3+ nomes, quase todos da mesma equipe
    (um primeiro nome comum, como MARIA, se espalha por várias equipes)."""
    PREFIXOS_NOME_BANCO.clear()
    if df_banco is None or df_banco.empty or "VENDEDOR_MASTER" not in df_banco.columns:
        return
    eq = df_banco["EQUIPE_MASTER"] if "EQUIPE_MASTER" in df_banco.columns else pd.Series([""] * len(df_banco), index=df_banco.index)
    primeiros = df_banco["VENDEDOR_MASTER"].fillna("").astype(str).str.strip().str.split().str[0].fillna("").str.upper()
    base = pd.DataFrame({"tok": primeiros, "eq": eq.fillna("").astype(str).str.strip()})
    base = base[(base["tok"].str.len() >= 2) & ~base["tok"].str.contains(r"\.", regex=True)]
    for tok, grupo in base.groupby("tok"):
        if len(grupo) >= 3 and (
            grupo["eq"].value_counts(normalize=True).iloc[0] >= 0.8 or tok not in PRIMEIROS_NOMES_COMUNS
        ):
            PREFIXOS_NOME_BANCO.add(tok)


def extrair_nome_pessoa_limpo(nome_bruto, apenas_primeiro=False):
    s = str(nome_bruto or "").strip()
    if not s:
        return ""

    s = re.sub(r"^[A-Z0-9]+(?:\.[A-Z0-9]+)+\.?\s+", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"^(?:SUP|GER|COORD|VAGO)\s+", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"^VAGO\s+", "", s, flags=re.IGNORECASE).strip()
    partes_pref = [p for p in s.split() if p not in ("-", "–")]
    while len(partes_pref) > 2 and (
        partes_pref[0].upper() in PREFIXOS_NOME_BANCO
        or re.fullmatch(r"[A-Z0-9]{3,}(?:GER|SUP)", partes_pref[0].upper())  # ex.: PEPSGER, PBXGER, PZOSUP
    ):
        partes_pref = partes_pref[1:]
    s = " ".join(partes_pref)
    s = re.sub(r"^(?:SUP|GER|COORD|VAGO)\s+", "", s, flags=re.IGNORECASE).strip()

    if not s:
        return str(nome_bruto).strip().title()

    partes = s.split()
    if apenas_primeiro:
        return partes[0].title()

    if len(partes) >= 2:
        if partes[1].upper() in {"DA", "DE", "DO", "DAS", "DOS", "E"} and len(partes) >= 3:
            return f"{partes[0].title()} {partes[1].lower()} {partes[2].title()}"
        return f"{partes[0].title()} {partes[1].title()}"
    return partes[0].title()

# ==============================================================================
# GERENCIADOR UNIFICADO DE MEMÓRIA
# ==============================================================================
def normalizar_texto(texto):
    s = str(texto).strip().upper()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s)

def similaridade_termo(termo, texto_completo):
    t_norm = normalizar_texto(termo)
    txt_norm = normalizar_texto(texto_completo)
    if not t_norm or not txt_norm:
        return 0.0
    if t_norm in txt_norm:
        return 1.0

    palavras_txt = txt_norm.split()
    palavras_t = t_norm.split()
    n = len(palavras_t)

    if len(palavras_txt) < n:
        return difflib.SequenceMatcher(None, t_norm, txt_norm).ratio()

    melhor = 0.0
    for i in range(len(palavras_txt) - n + 1):
        trecho = " ".join(palavras_txt[i:i+n])
        score = difflib.SequenceMatcher(None, t_norm, trecho).ratio()
        if score > melhor:
            melhor = score
    return melhor

def primeiro_dia_util(ano, mes):
    d = date(ano, mes, 1)
    while d.weekday() >= 5:
        d += timedelta(days=1)
    return d

def obter_ciclo_mensal_ativo(hoje=None):
    hoje = hoje or date.today()
    pdu_atual = primeiro_dia_util(hoje.year, hoje.month)
    if hoje <= pdu_atual:
        mes_ant = hoje.replace(day=1) - timedelta(days=1)
        return f"{mes_ant.year:04d}-{mes_ant.month:02d}"
    return f"{hoje.year:04d}-{hoje.month:02d}"

def extrair_industria_do_nome(nome_campanha, threshold=0.70):
    todas_industrias = {}
    for lista_ind in GERENCIAS_POR_INDUSTRIA.values():
        for ind in lista_ind:
            todas_industrias[normalizar_texto(ind)] = ind

    melhor_chave = None
    melhor_score = 0.0
    for chave in sorted(todas_industrias.keys(), key=len, reverse=True):
        sc = similaridade_termo(chave, nome_campanha)
        if sc > melhor_score:
            melhor_score = sc
            melhor_chave = chave

    if melhor_score >= threshold and melhor_chave:
        return todas_industrias[melhor_chave]

    limpo = re.sub(r"[-_–].*$", "", str(nome_campanha)).strip()
    return limpo if limpo else str(nome_campanha).strip()

def carregar_preferencias_appdata():
    ciclo_atual = obter_ciclo_mensal_ativo()
    estado_inicial = {
        "ciclo": ciclo_atual,
        "curto_prazo": {},
        "longo_prazo": {},
        "regras_permanentes": {},
    }

    try:
        if not os.path.exists(ARQUIVO_PREFERENCIAS):
            return estado_inicial

        with open(ARQUIVO_PREFERENCIAS, "r", encoding="utf-8") as f:
            dados = json.load(f)

        longo_prazo_preservado = dados.get("longo_prazo", {})
        if not isinstance(longo_prazo_preservado, dict):
            longo_prazo_preservado = {}

        regras_perm_preservadas = dados.get("regras_permanentes", {})
        if not isinstance(regras_perm_preservadas, dict):
            regras_perm_preservadas = {}

        if dados.get("ciclo") != ciclo_atual:
            novo_estado = {
                "ciclo": ciclo_atual,
                "curto_prazo": {},
                "longo_prazo": longo_prazo_preservado,
                "regras_permanentes": regras_perm_preservadas,
            }
            salvar_preferencias_appdata(novo_estado)
            return novo_estado

        dados.setdefault("curto_prazo", {})
        dados["longo_prazo"] = longo_prazo_preservado
        dados["regras_permanentes"] = regras_perm_preservadas
        return dados
    except Exception:
        return estado_inicial

def salvar_preferencias_appdata(dados):
    try:
        os.makedirs(PASTA_APPDATA, exist_ok=True)
        with open(ARQUIVO_PREFERENCIAS, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

def salvar_regra_fixada_gerencia(
    gerencia,
    campanhas_selecionadas,
    equipes_por_campanha=None,
    ocultar_zerados=False,
    col_zerados="",
    contexto="email",
):
    if not gerencia or not campanhas_selecionadas:
        return
    dados = carregar_preferencias_appdata()
    chave_ger = normalizar_texto(gerencia)
    lista_camps = sorted(list(set(campanhas_selecionadas)))

    eqs_limpas = {
        k: sorted(list(set(v)))
        for k, v in (equipes_por_campanha or {}).items()
        if k in lista_camps and v
    }

    reg_ger = dados["regras_permanentes"].setdefault(chave_ger, {})
    pacote_regra = {
        "campanhas": lista_camps,
        "equipes_por_campanha": eqs_limpas,
        "ocultar_zerados": bool(ocultar_zerados),
        "col_zerados": str(col_zerados or ""),
        "atualizado_em": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }

    if contexto == "email":
        reg_ger["email"] = pacote_regra
        pdf_existente = reg_ger.get("pdf", {})
        reg_ger["pdf"] = {
            **pacote_regra,
            "ocultar_zerados": pdf_existente.get("ocultar_zerados", pacote_regra["ocultar_zerados"]),
            "col_zerados": pdf_existente.get("col_zerados", pacote_regra["col_zerados"]),
        }
    else:
        reg_ger["pdf"] = pacote_regra

    industrias = [extrair_industria_do_nome(c) for c in lista_camps]
    reg_ind_lp = dados["longo_prazo"].setdefault(f"INDUSTRIAS__{chave_ger}", {})
    for ind in set(industrias):
        k_i = normalizar_texto(ind)
        if k_i:
            item = reg_ind_lp.setdefault(k_i, {"nome": ind, "usos": 0})
            item["nome"] = ind
            item["usos"] = int(item.get("usos", 0)) + LIMIAR_SUGESTAO

    salvar_preferencias_appdata(dados)

def remover_regra_fixada(gerencia, contexto="email"):
    dados = carregar_preferencias_appdata()
    chave_ger = normalizar_texto(gerencia)
    if chave_ger in dados.get("regras_permanentes", {}):
        dados["regras_permanentes"][chave_ger].pop(contexto, None)
        if not dados["regras_permanentes"][chave_ger]:
            del dados["regras_permanentes"][chave_ger]
    escopo_cp = f"{chave_ger}__{contexto}"
    if escopo_cp in dados.get("curto_prazo", {}):
        del dados["curto_prazo"][escopo_cp]
    salvar_preferencias_appdata(dados)

def registrar_escolha_memoria(
    escopo,
    categoria,
    valor_serializado,
    peso_longo_prazo=None,
    forcar_padrao=False,
):
    if not escopo or not categoria or not valor_serializado:
        return
    dados = carregar_preferencias_appdata()

    if forcar_padrao:
        dados["regras_permanentes"][f"GLOBAL__{escopo}__{categoria}"] = valor_serializado

    reg_cp = dados["curto_prazo"].setdefault(escopo, {})
    hist_cat = reg_cp.setdefault(categoria, {})
    hist_cat[valor_serializado] = int(hist_cat.get(valor_serializado, 0)) + 1

    reg_lp_cat = dados["longo_prazo"].setdefault(f"{escopo}__{categoria}", {})
    reg_lp_cat[valor_serializado] = int(reg_lp_cat.get(valor_serializado, 0)) + 1

    if peso_longo_prazo:
        chave_ger_lp, lista_inds = peso_longo_prazo
        reg_ind_lp = dados["longo_prazo"].setdefault(f"INDUSTRIAS__{chave_ger_lp}", {})
        for ind in set(lista_inds):
            k_i = normalizar_texto(ind)
            if k_i:
                item = reg_ind_lp.setdefault(k_i, {"nome": ind, "usos": 0})
                item["nome"] = ind
                item["usos"] = int(item.get("usos", 0)) + 1

    salvar_preferencias_appdata(dados)

def consultar_memoria(escopo, categoria):
    dados = carregar_preferencias_appdata()
    chave_perm = f"GLOBAL__{escopo}__{categoria}"
    perm_val = dados.get("regras_permanentes", {}).get(chave_perm)

    hist_cp = dados.get("curto_prazo", {}).get(escopo, {}).get(categoria, {})
    hist_lp = dados.get("longo_prazo", {}).get(f"{escopo}__{categoria}", {})

    melhor_cp_val, melhor_cp_cnt = None, 0
    for val, cnt in hist_cp.items():
        if int(cnt) > melhor_cp_cnt:
            melhor_cp_cnt = int(cnt)
            melhor_cp_val = val

    melhor_lp_val, melhor_lp_cnt = None, 0
    for val, cnt in hist_lp.items():
        if int(cnt) > melhor_lp_cnt:
            melhor_lp_cnt = int(cnt)
            melhor_lp_val = val

    res = {"auto": None, "auto_usos": 0, "sugerido": None, "sug_usos": 0, "permanente": False}

    if perm_val:
        res["auto"] = perm_val
        res["auto_usos"] = LIMIAR_AUTOPREENCHIMENTO
        res["sugerido"] = perm_val
        res["sug_usos"] = LIMIAR_AUTOPREENCHIMENTO
        res["permanente"] = True
    elif melhor_cp_val and melhor_cp_cnt >= LIMIAR_AUTOPREENCHIMENTO:
        res["auto"] = melhor_cp_val
        res["auto_usos"] = melhor_cp_cnt
        res["sugerido"] = melhor_cp_val
        res["sug_usos"] = melhor_cp_cnt
    elif melhor_cp_val and melhor_cp_cnt >= LIMIAR_SUGESTAO:
        res["sugerido"] = melhor_cp_val
        res["sug_usos"] = melhor_cp_cnt
    elif melhor_lp_val and melhor_lp_cnt >= LIMIAR_SUGESTAO:
        res["sugerido"] = melhor_lp_val
        res["sug_usos"] = melhor_lp_cnt

    return res

def registrar_uso_gerencia(
    gerencia,
    campanhas_selecionadas,
    ocultar_zerados=False,
    col_zerados="",
    contexto="pdf",
):
    if not gerencia or not campanhas_selecionadas:
        return
    escopo = f"{normalizar_texto(gerencia)}__{contexto}"
    assinatura = "||".join(sorted(list(set(campanhas_selecionadas))))
    industrias = [extrair_industria_do_nome(c) for c in campanhas_selecionadas]

    registrar_escolha_memoria(
        escopo=escopo,
        categoria="campanhas",
        valor_serializado=assinatura,
        peso_longo_prazo=(normalizar_texto(gerencia), industrias),
        forcar_padrao=False,
    )

    chave_zero = f"{int(bool(ocultar_zerados))}::{col_zerados}"
    registrar_escolha_memoria(
        escopo=escopo,
        categoria="zerados",
        valor_serializado=chave_zero,
        forcar_padrao=False,
    )

def obter_memoria_gerencia(gerencia, campanhas_disponiveis, contexto="pdf"):
    dados = carregar_preferencias_appdata()
    chave_ger = normalizar_texto(gerencia)
    regras_ger = dados.get("regras_permanentes", {}).get(chave_ger, {})

    regra_perm = regras_ger.get(contexto)
    origem = contexto
    if not regra_perm and contexto == "pdf" and "email" in regras_ger:
        regra_perm = regras_ger["email"]
        origem = "email"

    escopo = f"{chave_ger}__{contexto}"
    mem_camps = consultar_memoria(escopo, "campanhas")
    mem_zero = consultar_memoria(escopo, "zerados")

    camps_sug = (
        [c for c in mem_camps["sugerido"].split("||") if c in campanhas_disponiveis]
        if mem_camps["sugerido"]
        else []
    )

    if regra_perm:
        camps_auto = [c for c in regra_perm.get("campanhas", []) if c in campanhas_disponiveis]
        eqs_auto = {
            c: eqs
            for c, eqs in regra_perm.get("equipes_por_campanha", {}).items()
            if c in campanhas_disponiveis and eqs
        }
        hab_z = (bool(regra_perm.get("ocultar_zerados", False)), str(regra_perm.get("col_zerados", "")))
        return {
            "camps_auto": camps_auto,
            "equipes_auto": eqs_auto,
            "usos_auto": LIMIAR_AUTOPREENCHIMENTO,
            "permanente": True,
            "origem": origem,
            "camps_sug_memoria": list(dict.fromkeys(camps_auto + camps_sug)),
            "habito_zero": hab_z if hab_z[0] else None,
        }

    camps_auto = (
        [c for c in mem_camps["auto"].split("||") if c in campanhas_disponiveis]
        if mem_camps["auto"]
        else []
    )

    habito_zero = None
    if mem_zero["auto"] and "::" in mem_zero["auto"]:
        flag_str, col_z = mem_zero["auto"].split("::", 1)
        habito_zero = (flag_str == "1", col_z)

    return {
        "camps_auto": camps_auto,
        "equipes_auto": {},
        "usos_auto": mem_camps["auto_usos"],
        "permanente": False,
        "origem": contexto,
        "camps_sug_memoria": camps_sug,
        "habito_zero": habito_zero,
    }

def obter_sugestoes_longo_prazo(gerencia, lista_nomes_campanhas, threshold=0.70):
    dados = carregar_preferencias_appdata()
    chave_ger = normalizar_texto(gerencia)
    reg_lp = dados.get("longo_prazo", {}).get(f"INDUSTRIAS__{chave_ger}", {})

    industrias_promovidas = [
        info["nome"]
        for info in reg_lp.values()
        if isinstance(info, dict) and int(info.get("usos", 0)) >= LIMIAR_SUGESTAO
    ]

    if not industrias_promovidas:
        return [], []

    camps_lp = []
    for nome_camp in lista_nomes_campanhas:
        for ind in industrias_promovidas:
            if similaridade_termo(ind, nome_camp) >= threshold:
                camps_lp.append(nome_camp)
                break

    return camps_lp, sorted(list(set(industrias_promovidas)))

# ==============================================================================
# INTELIGÊNCIA DE CORES E MARCAS (FUZZY MATCHING 70%)
# ==============================================================================
MAPA_MARCAS = {
    "INDUSTRIA A": "#C8102E",
    "INDUSTRIA B": "#0057B8",
    "INDUSTRIA C": "#00843D",
    "INDUSTRIA D": "#6F4E37",
    "INDUSTRIA E": "#F2A900",
    "INDUSTRIA F": "#5B2C83",
    "INDUSTRIA G": "#00857C",
}

def identificar_cor_marca(nome_arquivo):
    nome_norm = normalizar_texto(nome_arquivo)

    for marca in sorted(MAPA_MARCAS.keys(), key=len, reverse=True):
        if marca in nome_norm:
            return MAPA_MARCAS[marca]

    melhor_marca = None
    maior_score = 0.0
    for marca in MAPA_MARCAS.keys():
        score = similaridade_termo(marca, nome_norm)
        if score > maior_score:
            maior_score, melhor_marca = score, marca

    if maior_score >= 0.70 and melhor_marca:
        return MAPA_MARCAS[melhor_marca]

    return "#808080"

def sugerir_gerencias_por_campanha(nome_campanha, gerencias_disponiveis, threshold=0.70):
    mapa_industria_gerencias = {}
    for gerencia, industrias in GERENCIAS_POR_INDUSTRIA.items():
        for ind in industrias:
            chave = normalizar_texto(ind)
            mapa_industria_gerencias.setdefault(chave, {"nome_exibicao": ind, "gerencias": set()})
            mapa_industria_gerencias[chave]["gerencias"].add(gerencia)

    dados_lp = carregar_preferencias_appdata().get("longo_prazo", {})
    for chave_secao, itens in dados_lp.items():
        if not chave_secao.startswith("INDUSTRIAS__") or not isinstance(itens, dict):
            continue
        ger_norm = chave_secao.replace("INDUSTRIAS__", "", 1)
        for chave_ind, info in itens.items():
            if isinstance(info, dict) and int(info.get("usos", 0)) >= LIMIAR_SUGESTAO:
                mapa_industria_gerencias.setdefault(chave_ind, {"nome_exibicao": info["nome"], "gerencias": set()})
                mapa_industria_gerencias[chave_ind]["gerencias"].add(ger_norm)

    melhor_chave = None
    melhor_score = 0.0

    for chave in sorted(mapa_industria_gerencias.keys(), key=len, reverse=True):
        score = similaridade_termo(chave, nome_campanha)
        if score > melhor_score:
            melhor_score = score
            melhor_chave = chave

    if melhor_score < threshold or not melhor_chave:
        return None, []

    info = mapa_industria_gerencias[melhor_chave]
    gerencias_alvo = info["gerencias"]

    sugeridas = []
    for ger_base in gerencias_disponiveis:
        for ger_cfg in gerencias_alvo:
            if similaridade_termo(ger_cfg, ger_base) >= 0.80:
                sugeridas.append(ger_base)
                break

    return info["nome_exibicao"], sorted(list(set(sugeridas)))

def sugerir_campanhas_para_gerencia_unica(gerencia_alvo, lista_nomes_campanhas, threshold=0.70, contexto="pdf"):
    industrias_alvo = set()
    for ger_cfg, lista_ind in GERENCIAS_POR_INDUSTRIA.items():
        if similaridade_termo(ger_cfg, gerencia_alvo) >= 0.80:
            for ind in lista_ind:
                industrias_alvo.add(ind)

    camps_lp, inds_lp = obter_sugestoes_longo_prazo(gerencia_alvo, lista_nomes_campanhas, threshold)
    for ind in inds_lp:
        industrias_alvo.add(ind)

    mem_info = obter_memoria_gerencia(gerencia_alvo, lista_nomes_campanhas, contexto=contexto)
    camps_mem_3x = mem_info["camps_sug_memoria"]

    campanhas_sugeridas = []
    for nome_camp in lista_nomes_campanhas:
        if nome_camp in camps_mem_3x:
            campanhas_sugeridas.append(nome_camp)
            continue
        for ind in industrias_alvo:
            if similaridade_termo(ind, nome_camp) >= threshold:
                campanhas_sugeridas.append(nome_camp)
                break

    return campanhas_sugeridas, list(set(camps_lp + camps_mem_3x))

def calcular_contraste_texto(hex_color):
    hex_color = hex_color.lstrip('#')
    if len(hex_color) != 6: return "#ffffff"
    r, g, b = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
    luminance = (0.299 * r + 0.587 * g + 0.114 * b)
    return "#000000" if luminance > 140 else "#ffffff"

def hex_para_rgb(hex_color):
    h = hex_color.lstrip("#")
    if len(h) != 6:
        return (128, 128, 128)
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))

# ==============================================================================
# FILTRO DE HIERARQUIA (SEPARAÇÃO DE VENDEDORES VS GERENTES / SUPERVISORES)
# ==============================================================================
def classificar_papel_hierarquico(categoria_str, nome_str=""):
    cat_n = normalizar_texto(categoria_str)
    nome_n = normalizar_texto(nome_str)

    if any(t in cat_n for t in ("GERENTE", "GERENCIA")) or re.match(r"^(GER|GERENTE)\b", nome_n) or ".GER " in nome_n:
        return "GERENTE"
    if (
        any(t in cat_n for t in ("SUPERVISOR", "SUPERVISAO", "COORDENADOR", "COORDENACAO"))
        or re.match(r"^(SUP|SUPERVISOR|COORD|COORDENADOR)\b", nome_n)
        or ".SUP " in nome_n
    ):
        return "SUPERVISOR"
    if any(t in cat_n for t in ("INTERNO", "COMPRAS")) or re.match(r"^(COMPRAS|INTERNO)\b", nome_n):
        return "APOIO"
    return "VENDEDOR"

def mascara_apenas_vendedores(df):
    if df.empty:
        return pd.Series([], dtype=bool, index=df.index)

    cats = df["CATEGORIA"] if "CATEGORIA" in df.columns else pd.Series([""] * len(df), index=df.index)
    nomes = df["VENDEDOR"] if "VENDEDOR" in df.columns else pd.Series([""] * len(df), index=df.index)

    return pd.Series(
        [classificar_papel_hierarquico(c, n) == "VENDEDOR" for c, n in zip(cats, nomes)],
        index=df.index,
    )

def filtrar_base_para_totais(df, apenas_vendedores=True):
    if not apenas_vendedores or df.empty:
        return df
    return df[mascara_apenas_vendedores(df)]

# ==============================================================================
# FUNÇÕES DE LEITURA, IMAGEM DA MECÂNICA E BANCO DE VENDEDORES (COM E-MAIL)
# ==============================================================================
def listar_arquivos(pasta):
    if not os.path.exists(pasta): return {}
    arquivos = glob.glob(os.path.join(pasta, "*.xlsx"))
    return {os.path.basename(f).replace(".xlsx", ""): f for f in sorted(arquivos) if not os.path.basename(f).startswith("~$")}

# ==============================================================================
# CACHE EM DISCO DA EXTRAÇÃO (%APPDATA%\PortalCampanhasTrade\cache_leitura)
# - Chave = hash SHA-256 do conteúdo do arquivo + versão da lógica de leitura.
# - Arquivo igual -> carrega a tabela/imagens já extraídas (sobrevive a reiniciar o servidor).
# - Arquivo alterado (qualquer byte) -> extrai de novo e grava.
# ==============================================================================
VERSAO_LEITURA = "leit-v3"
VERSAO_LEITURA_MEG = "m2"
PASTA_CACHE_LEITURA = os.path.join(PASTA_APPDATA, "cache_leitura")
DIAS_MANTER_CACHE_LEITURA = 60


def _hash_arquivo(caminho):
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for bloco_bytes in iter(lambda: f.read(1024 * 1024), b""):
            h.update(bloco_bytes)
    return h.hexdigest()


def _caminho_cache_leitura(tipo, hash_arq):
    # "meg" tem versão própria (leitura da aba Meta Distribuidora mudou sem precisar reler as outras extrações)
    sufixo = VERSAO_LEITURA_MEG if tipo == "meg" else ""
    return os.path.join(PASTA_CACHE_LEITURA, f"{tipo}_{VERSAO_LEITURA}{sufixo}_{hash_arq}.pkl")


def _ler_cache_leitura(tipo, caminho_arquivo):
    """Devolve (hash, objeto) — objeto None quando não há cache válido."""
    try:
        h = _hash_arquivo(caminho_arquivo)
    except Exception:
        return None, None
    p = _caminho_cache_leitura(tipo, h)
    if os.path.exists(p):
        try:
            with open(p, "rb") as f:
                obj = pickle.load(f)
            try:
                os.utime(p, None)  # marca como usado (limpeza por idade)
            except Exception:
                pass
            return h, obj
        except Exception:
            try:
                os.remove(p)
            except Exception:
                pass
    return h, None


def _gravar_cache_leitura(tipo, hash_arq, obj):
    if not hash_arq:
        return
    try:
        os.makedirs(PASTA_CACHE_LEITURA, exist_ok=True)
        p = _caminho_cache_leitura(tipo, hash_arq)
        tmp = p + ".tmp"
        with open(tmp, "wb") as f:
            pickle.dump(obj, f, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(tmp, p)
    except Exception:
        pass


def limpar_cache_leitura(caminho_arquivo=None, so_antigos=False):
    """Sem argumento: apaga todo o cache de extração. Com arquivo: só o dele. so_antigos: sem uso há 60+ dias."""
    if not os.path.isdir(PASTA_CACHE_LEITURA):
        return
    alvo_hash = None
    if caminho_arquivo:
        try:
            alvo_hash = _hash_arquivo(caminho_arquivo)
        except Exception:
            return
    limite = datetime.now().timestamp() - DIAS_MANTER_CACHE_LEITURA * 86400
    for nome in os.listdir(PASTA_CACHE_LEITURA):
        p = os.path.join(PASTA_CACHE_LEITURA, nome)
        try:
            if so_antigos:
                if os.path.getmtime(p) < limite or VERSAO_LEITURA not in nome:
                    os.remove(p)
            elif alvo_hash is None or alvo_hash in nome:
                os.remove(p)
        except Exception:
            continue


@st.cache_data
def extrair_imagens_mecanica(caminho_arquivo, mtime):
    h, obj = _ler_cache_leitura("mec", caminho_arquivo)
    if obj is not None:
        return obj
    res = _extrair_imagens_mecanica_excel(caminho_arquivo)
    if res is not None:
        _gravar_cache_leitura("mec", h, res)
        return res
    return False, "", []


def _extrair_imagens_mecanica_excel(caminho_arquivo):
    try:
        wb = openpyxl.load_workbook(caminho_arquivo, data_only=True)
        aba_alvo = None
        for nome_aba in wb.sheetnames:
            if "MECANICA" in normalizar_texto(nome_aba):
                aba_alvo = nome_aba
                break

        if not aba_alvo:
            wb.close()
            return False, "", []

        ws = wb[aba_alvo]
        imagens_bytes = []
        for img in getattr(ws, "_images", []):
            try:
                dados = img._data()
                if dados:
                    imagens_bytes.append(dados)
            except Exception:
                continue

        wb.close()
        return True, aba_alvo, imagens_bytes
    except Exception:
        return None  # erro de leitura: não grava cache (tenta de novo na próxima)

@st.cache_data
def carregar_banco_vendedores(caminho, mtime_banco=0):
    try:
        if not os.path.exists(caminho): return pd.DataFrame()
        df_banco = pd.read_excel(caminho, header=1)
        df_banco.columns = [str(c).strip() for c in df_banco.columns]

        col_email_original = None
        for col in df_banco.columns:
            c_norm = normalizar_texto(col).replace("_", "").replace("-", "").replace(" ", "")
            if c_norm == "EMAIL":
                col_email_original = col
                break
        if col_email_original is None and len(df_banco.columns) >= 8:
            col_email_original = df_banco.columns[7]

        mapa_renomear = {
            "Gerencia": "GERENCIA_MASTER",
            "Equipe": "EQUIPE_MASTER",
            "CodVend": "COD",
            "Vend": "VENDEDOR_MASTER",
            "Categ": "CATEGORIA_MASTER",
        }
        if col_email_original:
            mapa_renomear[col_email_original] = "EMAIL_MASTER"

        df_banco = df_banco.rename(columns=mapa_renomear)

        if "COD" in df_banco.columns:
            df_banco["COD"] = df_banco["COD"].apply(lambda v: "" if pd.isna(v) else str(v).strip()).str.replace(r"\.0$", "", regex=True).str.strip()
        for col in ["GERENCIA_MASTER", "EQUIPE_MASTER", "VENDEDOR_MASTER", "CATEGORIA_MASTER", "EMAIL_MASTER"]:
            if col in df_banco.columns:
                df_banco[col] = df_banco[col].apply(lambda v: "" if pd.isna(v) else str(v).strip())
        return df_banco
    except Exception:
        return pd.DataFrame()

def converter_numero(valor):
    if pd.isna(valor) or isinstance(valor, bool): return float("nan")
    if isinstance(valor, (int, float)): return float(valor)
    s = str(valor).strip()
    if not s or s.upper() in ("-", "--", "N/A", "NAN", "NONE", "R$", "R$ -", "R$ - "): return float("nan")
    eh_pct = "%" in s
    s = s.replace("R$", "").replace("%", "").replace("\u00a0", "").replace(" ", "")
    if not s or s in ("-", "--", "."): return float("nan")
    if "," in s: s = s.replace(".", "").replace(",", ".")
    try: return float(s) / 100.0 if eh_pct else float(s)
    except ValueError: return float("nan")

def extrair_serie_numerica(serie):
    if pd.api.types.is_numeric_dtype(serie): return pd.to_numeric(serie, errors="coerce").astype(float)
    return serie.apply(converter_numero).astype(float)

def limpar_codigo(v):
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s

def deduplicar_nomes(nomes):
    vistos, saida = {}, []
    for n in nomes:
        if n in vistos: vistos[n] += 1; saida.append(f"{n}_{vistos[n]}")
        else: vistos[n] = 0; saida.append(n)
    return saida

def achar_cabecalho_somente_cod(df_scan):
    for i, row in df_scan.iterrows():
        valores = [normalizar_texto(v) for v in row.values if pd.notna(v)]
        if "COD" in valores: return i, [c for c in PALAVRAS_CHAVE_ANCORA if c in valores]
    return None, []

def remover_colunas_duplicadas_semanticas(df, ancoras):
    cols_manter, chaves_vistas = [], set()
    for col in df.columns:
        chave_norm = normalizar_texto(re.sub(r"_\d+$", "", str(col).strip()))
        if chave_norm == "CATEG": chave_norm = "CATEGORIA"
        if chave_norm in {"COD", "VENDEDOR", "EQUIPE", "CATEGORIA", "GERENCIA"}:
            if chave_norm not in chaves_vistas:
                chaves_vistas.add(chave_norm)
                cols_manter.append(col)
        else: cols_manter.append(col)
    return df[cols_manter]

@st.cache_data
def ler_campanha_dinamica(caminho_arquivo, mtime):
    h, obj = _ler_cache_leitura("tab", caminho_arquivo)
    if obj is not None:
        return obj
    res = _ler_campanha_excel(caminho_arquivo)
    if not res[3]:  # sem erro: guarda a extração
        _gravar_cache_leitura("tab", h, res)
    return res


def _ler_campanha_excel(caminho_arquivo):
    try:
        xls = pd.ExcelFile(caminho_arquivo)
        abas = {str(s).strip().upper(): s for s in xls.sheet_names}
        nome_aba_oficial = next((nr for au, nr in abas.items() if "ACOMP" in au), None)

        if not nome_aba_oficial: return pd.DataFrame(), [], "", "Erro: O arquivo não possui aba contendo 'ACOMP'."

        df_bruto = pd.read_excel(caminho_arquivo, sheet_name=nome_aba_oficial, header=None)
        linha, ancoras = achar_cabecalho_somente_cod(df_bruto.head(100))

        if linha is None: return pd.DataFrame(), [], nome_aba_oficial, f"A aba '{nome_aba_oficial}' existe, mas a tabela (falta COD) não foi encontrada nela."

        nomes = []
        for c in range(df_bruto.shape[1]):
            base = df_bruto.iloc[linha, c]
            if pd.isna(base) or not str(base).strip():
                acima = df_bruto.iloc[linha - 1, c] if linha > 0 else None
                if acima is not None and pd.notna(acima) and str(acima).strip(): nomes.append(str(acima).strip().upper())
                else: nomes.append(f"REMOVER_{c}")
            else: nomes.append(str(base).strip().upper())

        df = df_bruto.iloc[linha + 1 :].copy()
        df.columns = deduplicar_nomes(nomes)
        df = df.loc[:, ~df.columns.str.startswith("REMOVER_")]
        df = df.dropna(how="all")

        if "COD" in df.columns:
            df = df.dropna(subset=["COD"])
            df = df[~df["COD"].astype(str).str.contains("TOTAL|SUBTOTAL", case=False, na=False)]
            df = df[df["COD"].astype(str).str.strip() != ""]

        df = remover_colunas_duplicadas_semanticas(df, ancoras)

        rename_ancoras = {}
        for c in df.columns:
            norm = normalizar_texto(re.sub(r"_\d+$", "", c))
            if norm == "CATEG": rename_ancoras[c] = "CATEGORIA"
            elif norm in {"COD", "VENDEDOR", "EQUIPE", "CATEGORIA", "GERENCIA"}: rename_ancoras[c] = norm
        df = df.rename(columns=rename_ancoras)

        ancoras_presentes = [c for c in ["COD", "VENDEDOR", "EQUIPE", "CATEGORIA", "GERENCIA"] if c in df.columns]

        for col in df.columns:
            if col in ancoras_presentes: df[col] = df[col].apply(lambda v: "" if pd.isna(v) else limpar_codigo(v))
            else:
                convertida = extrair_serie_numerica(df[col])
                nao_nulos = df[col].apply(lambda v: pd.notna(v) and str(v).strip() not in ("", "-", "--")).sum()
                if nao_nulos > 0 and convertida.notna().sum() / nao_nulos >= 0.6: df[col] = convertida
                else: df[col] = df[col].apply(lambda v: "" if pd.isna(v) else str(v).strip())

        if df.empty: return pd.DataFrame(), ancoras_presentes, nome_aba_oficial, ""
        return df.reset_index(drop=True), ancoras_presentes, nome_aba_oficial, ""
    except Exception as e:
        return pd.DataFrame(), [], "", f"Erro ao ler a aba: {e}"

def _somar_gestores_campanha(nome_campanha):
    """Opção da ⚙️: somar vendedores nas linhas de Gerente/Supervisor zeradas (padrão: não)."""
    if not nome_campanha:
        return False
    try:
        camps = _carregar_config_campanhas()["campanhas"]
        cfg = camps.get(nome_campanha)
        if not isinstance(cfg, dict):
            cfg = _herdar_config(nome_campanha, dict(camps))
        return bool(cfg.get("somar_gestores", False)) if isinstance(cfg, dict) else False
    except Exception:
        return False


def enriquecer_com_banco(df_resultados, df_banco, nome_campanha=None):
    df_enr = df_resultados.copy()
    if not df_banco.empty and "COD" in df_enr.columns:
        cols_banco = [c for c in ["COD", "VENDEDOR_MASTER", "GERENCIA_MASTER", "EQUIPE_MASTER", "CATEGORIA_MASTER"] if c in df_banco.columns]
        df_enr = pd.merge(df_enr, df_banco[cols_banco].drop_duplicates(subset=["COD"]), on="COD", how="left")

        mapeamento = {"VENDEDOR": "VENDEDOR_MASTER", "GERENCIA": "GERENCIA_MASTER", "EQUIPE": "EQUIPE_MASTER", "CATEGORIA": "CATEGORIA_MASTER"}
        for col_dest, col_src in mapeamento.items():
            if col_src in df_enr.columns:
                base_atual = df_enr[col_dest].astype(str).str.strip() if col_dest in df_enr.columns else pd.Series([""] * len(df_enr), index=df_enr.index)
                master_val = df_enr[col_src].fillna("").astype(str).str.strip()
                df_enr[col_dest] = master_val.where(master_val != "", base_atual)
                df_enr = df_enr.drop(columns=[col_src])

    anc = [c for c in ["COD", "VENDEDOR", "EQUIPE", "CATEGORIA", "GERENCIA"] if c in df_enr.columns]
    if _somar_gestores_campanha(nome_campanha):
        df_enr = consolidar_linhas_gestao(df_enr, anc)
    else:
        df_enr.attrs["linhas_gestao_calculadas"] = 0
    return df_enr, anc


# Colunas que NÃO são somadas para a linha do gestor (prêmio é individual; ranking/posição não somam)
COLUNAS_NAO_SOMAR_GESTAO = ("PREMI", "RANK", "POSICAO", "CLASSIF")


def consolidar_linhas_gestao(df, ancoras):
    """
    Linhas de Gerente/Supervisor que vêm SEM valores na planilha (tudo zero/vazio) recebem a soma
    dos vendedores abaixo deles, usando a hierarquia do Banco de Vendedores:
      - Supervisor = vendedores da mesma EQUIPE;
      - Gerente    = vendedores da mesma GERENCIA.
    Linhas que já trazem valores (campanha já consolidada) são mantidas como estão.
    Colunas % que são realizado/meta são recalculadas pela razão das somas; outras % usam a média.
    """
    df.attrs["linhas_gestao_calculadas"] = 0
    if df is None or df.empty:
        return df
    cols_num = [c for c in df.columns if c not in ancoras and pd.api.types.is_numeric_dtype(df[c])]
    if not cols_num:
        return df

    cats = df["CATEGORIA"] if "CATEGORIA" in df.columns else pd.Series([""] * len(df), index=df.index)
    noms = df["VENDEDOR"] if "VENDEDOR" in df.columns else pd.Series([""] * len(df), index=df.index)
    papeis = pd.Series([classificar_papel_hierarquico(c, n) for c, n in zip(cats, noms)], index=df.index)
    if not papeis.isin(["GERENTE", "SUPERVISOR"]).any():
        return df
    eh_vend = papeis == "VENDEDOR"
    if not eh_vend.any():
        return df

    cols_somar = [c for c in cols_num if not any(k in normalizar_texto(c) for k in COLUNAS_NAO_SOMAR_GESTAO)]
    cols_pct = [c for c in cols_somar if tipo_coluna(c, df[c]) == "pct"]
    cols_add = [c for c in cols_somar if c not in cols_pct]
    col_meta, col_real = _detectar_colunas_meta_realizado(df[eh_vend], cols_num)
    inds_g = detectar_indicadores(df[eh_vend], cols_num)
    pct_par = {c: _par_meta_real_da_pct(c, inds_g, col_meta, col_real) for c in cols_pct}
    pct_razao = {
        c for c in cols_pct
        if pct_par[c][0] and pct_par[c][1] and _pct_eh_realizado_sobre_meta(df[eh_vend], c, pct_par[c][0], pct_par[c][1])
    }

    df = df.copy()
    n_calc = 0
    for nivel, col_grupo in (("SUPERVISOR", "EQUIPE"), ("GERENTE", "GERENCIA")):
        if col_grupo not in df.columns:
            continue
        grupos = df[col_grupo].fillna("").astype(str).str.strip()
        for idx in df.index[papeis == nivel]:
            valores = pd.to_numeric(df.loc[idx, cols_somar], errors="coerce").fillna(0.0)
            if float(valores.abs().sum()) > 0:
                continue  # a planilha já traz o consolidado deste gestor
            grupo = grupos.loc[idx]
            if not grupo:
                continue
            base = df[(grupos == grupo) & eh_vend]
            if base.empty:
                continue
            for c in cols_add:
                df.at[idx, c] = float(pd.to_numeric(base[c], errors="coerce").fillna(0.0).sum())
            for c in cols_pct:
                if c in pct_razao:
                    soma_meta = float(pd.to_numeric(base[pct_par[c][0]], errors="coerce").fillna(0.0).sum())
                    soma_real = float(pd.to_numeric(base[pct_par[c][1]], errors="coerce").fillna(0.0).sum())
                    df.at[idx, c] = (soma_real / soma_meta) if soma_meta else float("nan")
                else:
                    df.at[idx, c] = float(pd.to_numeric(base[c], errors="coerce").mean())
            n_calc += 1
    df.attrs["linhas_gestao_calculadas"] = n_calc
    return df

# ==============================================================================
# FORMATAÇÃO VISUAL, ESTILOS, HTML, PDF E POWERPOINT (PPTX)
# ==============================================================================
def tipo_coluna(nome, serie_original):
    n = normalizar_texto(nome).replace("_", " ")
    palavras_nome = n.split()

    def contem_palavra_chave(chaves):
        for chave in chaves:
            if chave in n:
                return True
            for palavra in palavras_nome:
                if difflib.SequenceMatcher(None, chave, palavra).ratio() >= 0.75:
                    return True
        return False

    chaves_pct = ["%", "ATING", "PERCENT", "ATINGIMENTO", "PERCENTUAL"]
    if contem_palavra_chave(chaves_pct):
        return "pct"

    chaves_nao_moeda = [
        "CUPOM", "CUPONS", "QTD", "QUANTIDADE", "UNID", "UNIDADES",
        "CAIXA", "CAIXAS", "CX", "PONTO", "PONTOS", "POSITIV", "MIX", "SKU", "ITEM", "ITENS",
    ]
    eh_contagem = contem_palavra_chave(chaves_nao_moeda)

    if not eh_contagem:
        chaves_moeda = ["R$", "PREMI", "PREMIO", "FAT", "VALOR", "VENDA", "ORCADO", "DESCONTO", "LUCRO"]
        if contem_palavra_chave(chaves_moeda):
            return "moeda"

    amostra_textual = serie_original.dropna().astype(str).str.upper()
    if amostra_textual.str.contains(r"R\$", regex=True).any():
        return "moeda"
    if amostra_textual.str.contains(r"%", regex=True).any():
        return "pct"

    vals = extrair_serie_numerica(serie_original).dropna()
    if not eh_contagem and len(vals) and vals.between(-1.5, 1.5).all() and not (vals % 1 == 0).all():
        return "pct"
    if len(vals) and (vals % 1 == 0).all():
        return "int"

    return "dec"

def get_formatter(t):
    def formatter(x):
        if pd.isna(x) or x == "": return ""
        if t == "pct": return f"{x * 100:,.2f}%".replace(",", "X").replace(".", ",").replace("X", ".")
        elif t == "moeda": return f"R$ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        elif t == "int": return f"{int(x):,}".replace(",", ".")
        else: return f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return formatter

def formatar_valor_unico(x, tipo):
    return get_formatter(tipo)(x)

def formatar_valores_df(df, colunas_numericas, df_base_para_inferencia):
    out = df.copy()
    for col in colunas_numericas:
        if col not in out.columns: continue
        tipo = tipo_coluna(col, extrair_serie_numerica(df_base_para_inferencia[col]))
        out[col] = out[col].apply(get_formatter(tipo))
    # Célula vazia nunca vira "nan" no PDF/e-mail (ex.: coluna RANK sem valor neste recorte)
    out = out.astype(object).where(out.notna(), "")
    out = out.apply(lambda s: s.map(lambda v: "" if str(v).strip().lower() in ("nan", "none", "nat") else v))
    return out

def tabela_para_html(df, cor_fundo, cor_texto):
    th = (f"background-color:{cor_fundo};color:{cor_texto};padding:10px;"
          f"border-bottom:2px solid {cor_fundo};text-align:center;font-size:13px;")
    linhas = ['<table style="width:100%;border-collapse:collapse;font-family:Arial,sans-serif;">', "<thead><tr>"]
    for c in df.columns: linhas.append(f'<th style="{th}">{html.escape(str(c))}</th>')
    linhas.append("</tr></thead><tbody>")

    for i, (_, row) in enumerate(df.iterrows()):
        is_total = "TOTAL" in str(row.iloc[0]).upper()
        fundo = cor_fundo if is_total else ("#f8fafc" if i % 2 else "#ffffff")
        peso = "bold" if is_total else "normal"
        texto = cor_texto if is_total else "#1e293b"
        td = (f"padding:8px 10px;border-bottom:1px solid #e2e8f0;text-align:center;"
              f"color:{texto};font-size:13px;background-color:{fundo};font-weight:{peso};")
        linhas.append("<tr>" + "".join(f'<td style="{td}">{html.escape(str(v))}</td>' for v in row.values) + "</tr>")
    linhas.append("</tbody></table>")
    return "".join(linhas)

def _pct_eh_realizado_sobre_meta(df_calc, col_pct, col_meta, col_real, tolerancia=0.005):
    """Confere nos dados se a coluna % é realizado/meta linha a linha (>= 90% das linhas com meta)."""
    m = extrair_serie_numerica(df_calc[col_meta])
    r = extrair_serie_numerica(df_calc[col_real])
    p = extrair_serie_numerica(df_calc[col_pct])
    ok = (m > 0) & p.notna() & r.notna()
    if ok.sum() == 0:
        return False
    return float(((p[ok] - r[ok] / m[ok]).abs() <= tolerancia).mean()) >= 0.9


def calcular_linha_totais(df_fonte, nome_da_linha, colunas_numericas, ordem_colunas, apenas_vendedores=True):
    df_calc = filtrar_base_para_totais(df_fonte, apenas_vendedores=apenas_vendedores)
    col_meta_t, col_real_t = (None, None)
    if not df_calc.empty:
        col_meta_t, col_real_t = _detectar_colunas_meta_realizado(
            df_calc, [c for c in colunas_numericas if c in df_calc.columns]
        )
    inds_t = detectar_indicadores(df_calc, [c for c in colunas_numericas if c in df_calc.columns]) if not df_calc.empty else []
    linha = {}
    for col in ordem_colunas:
        if col in colunas_numericas:
            s_num = extrair_serie_numerica(df_calc[col])
            tipo = tipo_coluna(col, s_num)
            cm_t, cr_t = _par_meta_real_da_pct(col, inds_t, col_meta_t, col_real_t)
            if (
                tipo == "pct" and cm_t and cr_t
                and _pct_eh_realizado_sobre_meta(df_calc, col, cm_t, cr_t)
            ):
                soma_meta = float(extrair_serie_numerica(df_calc[cm_t]).sum())
                soma_real = float(extrair_serie_numerica(df_calc[cr_t]).sum())
                linha[col] = (soma_real / soma_meta) if soma_meta else float("nan")
            else:
                linha[col] = s_num.mean() if tipo == "pct" else s_num.sum()
        else: linha[col] = ""
    linha[ordem_colunas[0]] = nome_da_linha
    return linha

def gerar_card(titulo, df_formatado, cor_fundo, cor_texto, regras):
    return Template(TEMPLATE_CARD_HTML).render(
        titulo=html.escape(titulo),
        cor=cor_fundo,
        cor_texto=cor_texto,
        data=datetime.now().strftime("%d/%m/%Y"),
        regras=html.escape(regras).strip(),
        tabela_html=tabela_para_html(df_formatado, cor_fundo, cor_texto),
    )

def _texto_latin1_seguro(texto):
    s = str(texto)
    substituicoes = {
        "\u2014": "-",   # em dash (—)
        "\u2013": "-",   # en dash (–)
        "\u2212": "-",   # minus sign (−)
        "\u00b7": "-",   # middle dot (·)
        "\u2022": "-",   # bullet (•)
        "\u201c": '"',
        "\u201d": '"',
        "\u2018": "'",
        "\u2019": "'",
        "\u2026": "...",
    }
    for orig, dest in substituicoes.items():
        s = s.replace(orig, dest)
    return s.encode("latin-1", "replace").decode("latin-1")

def _ajustar_texto_celula_pdf(pdf_obj, texto, largura_celula_mm):
    txt = _texto_latin1_seguro(texto).strip()
    largura_max_texto = max(2.0, largura_celula_mm - 2.2)
    if pdf_obj.get_string_width(txt) <= largura_max_texto:
        return txt
    while len(txt) > 1 and pdf_obj.get_string_width(txt + ".") > largura_max_texto:
        txt = txt[:-1]
    return txt + "." if len(txt) > 1 else txt

def gerar_pdf_consolidado(pacotes_campanhas, titulo_geral="", filtros_resumo="", incluir_capa=True):
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_margins(left=10, top=10, right=10)
    pdf.set_auto_page_break(auto=True, margin=12)

    largura_util = pdf.w - 20

    if incluir_capa and len(pacotes_campanhas) > 1:
        pdf.add_page()
        pdf.set_fill_color(30, 41, 59)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 18)
        cab_capa = titulo_geral if titulo_geral else "Caderno Consolidado de Campanhas"
        pdf.cell(largura_util, 14, _ajustar_texto_celula_pdf(pdf, cab_capa, largura_util), ln=True, align="C", fill=True)

        pdf.set_font("Helvetica", "", 10)
        sub_capa = f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        if filtros_resumo:
            sub_capa += f"  |  {filtros_resumo}"
        pdf.cell(largura_util, 8, _ajustar_texto_celula_pdf(pdf, sub_capa, largura_util), ln=True, align="C", fill=True)
        pdf.ln(8)

        pdf.set_text_color(30, 41, 59)
        pdf.set_font("Helvetica", "B", 12)
        pdf.cell(largura_util, 8, _texto_latin1_seguro(f"Campanhas incluidas neste caderno ({len(pacotes_campanhas)}):"), ln=True)
        pdf.ln(2)

        for idx, pac in enumerate(pacotes_campanhas, start=1):
            r_m, g_m, b_m = hex_para_rgb(pac["cor_fundo"])
            y_atual = pdf.get_y()
            pdf.set_fill_color(r_m, g_m, b_m)
            pdf.rect(10, y_atual, 4, 10, style="F")

            if idx % 2 == 0:
                pdf.set_fill_color(226, 232, 240)
            else:
                pdf.set_fill_color(248, 250, 252)
            pdf.set_x(14)
            pdf.set_font("Helvetica", "B", 10)
            pdf.set_text_color(15, 23, 42)
            eqs_pac = pac.get("equipes_restritas", [])
            tag_eq = f" [Equipes: {', '.join(eqs_pac)}]" if eqs_pac else ""
            info_linha = f"  {idx}. {pac['titulo']}{tag_eq}   ({pac['qtd_registros']} participante(s))"
            pdf.cell(largura_util - 4, 10, _ajustar_texto_celula_pdf(pdf, info_linha, largura_util - 4), ln=True, fill=True)
            pdf.ln(1.5)

    for pac in pacotes_campanhas:
        titulo = pac["titulo"]
        df_formatado = pac["df_formatado"]
        cor_fundo = pac["cor_fundo"]
        cor_texto = pac["cor_texto"]
        regras = pac.get("regras", "")
        imagens_mecanica = pac.get("imagens_mecanica", [])
        alerta_estrutura = pac.get("alerta_estrutura", "")
        eqs_pac = pac.get("equipes_restritas", [])

        r_bg, g_bg, b_bg = hex_para_rgb(cor_fundo)
        r_tx, g_tx, b_tx = hex_para_rgb(cor_texto)

        def desenhar_banner_campanha(etiqueta_secao=""):
            pdf.set_fill_color(r_bg, g_bg, b_bg)
            pdf.set_text_color(r_tx, g_tx, b_tx)
            pdf.set_font("Helvetica", "B", 13)
            titulo_topo = f"{titulo} - {etiqueta_secao}" if etiqueta_secao else titulo
            pdf.cell(largura_util, 10, _ajustar_texto_celula_pdf(pdf, titulo_topo, largura_util), ln=True, align="C", fill=True)

            pdf.set_font("Helvetica", "", 8.5)
            sub = f"Atualizado em {datetime.now().strftime('%d/%m/%Y')}"
            if filtros_resumo:
                sub += f"  |  {filtros_resumo}"
            if eqs_pac:
                sub += f"  |  Equipes: {', '.join(eqs_pac)}"
            pdf.cell(largura_util, 5.5, _ajustar_texto_celula_pdf(pdf, sub, largura_util), ln=True, align="C", fill=True)
            pdf.ln(3)

        if imagens_mecanica:
            for idx_img, img_bytes in enumerate(imagens_mecanica):
                pdf.add_page()
                desenhar_banner_campanha("Mecânica e Regulamento")
                try:
                    pil_img = Image.open(io.BytesIO(img_bytes))
                    if pil_img.mode in ("RGBA", "P"):
                        pil_img = pil_img.convert("RGB")
                    buf_jpg = io.BytesIO()
                    pil_img.save(buf_jpg, format="JPEG", quality=92)
                    buf_jpg.seek(0)

                    w_px, h_px = pil_img.size
                    aspect = h_px / float(w_px) if w_px else 0.7

                    y_inicio = pdf.get_y()
                    altura_disponivel = (pdf.h - 10) - y_inicio
                    largura_disponivel = largura_util

                    img_w = largura_disponivel
                    img_h = img_w * aspect
                    if img_h > altura_disponivel:
                        img_h = altura_disponivel
                        img_w = img_h / aspect

                    x_centralizado = 10 + (largura_disponivel - img_w) / 2
                    y_centralizado = y_inicio + (altura_disponivel - img_h) / 2

                    pdf.image(buf_jpg, x=x_centralizado, y=y_centralizado, w=img_w, h=img_h)
                except Exception:
                    continue

        pdf.add_page()
        desenhar_banner_campanha("Acompanhamento de Resultados")

        if alerta_estrutura:
            pdf.set_fill_color(241, 245, 249)
            pdf.set_text_color(51, 65, 85)
            pdf.set_draw_color(148, 163, 184)
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.cell(
                largura_util,
                6.5,
                _ajustar_texto_celula_pdf(pdf, f"Nota: {alerta_estrutura}", largura_util),
                border=1,
                ln=True,
                align="L",
                fill=True,
            )
            pdf.ln(2.5)

        if regras and regras.strip():
            pdf.set_fill_color(226, 232, 240)
            pdf.set_text_color(30, 41, 59)
            pdf.set_font("Helvetica", "B", 9.5)
            pdf.cell(largura_util, 6, _texto_latin1_seguro("Observações / Regras:"), ln=True, fill=True)
            pdf.set_font("Helvetica", "", 8.5)
            pdf.multi_cell(largura_util, 5, _texto_latin1_seguro(regras.strip()), fill=True)
            pdf.ln(3)

        colunas = list(df_formatado.columns)
        n_cols = max(1, len(colunas))

        pesos = []
        for c in colunas:
            c_up = normalizar_texto(c)
            if "VENDEDOR" in c_up:
                pesos.append(2.5)
            elif "EQUIPE" in c_up or "GERENCIA" in c_up:
                pesos.append(1.4)
            elif c_up == "COD":
                pesos.append(0.65)
            elif len(c_up) >= 16:
                pesos.append(1.25)
            else:
                pesos.append(1.0)
        soma_pesos = sum(pesos)
        larguras = [(p / soma_pesos) * largura_util for p in pesos]

        if n_cols <= 6:
            fonte_tabela = 8.5
        elif n_cols <= 8:
            fonte_tabela = 7.2
        elif n_cols <= 10:
            fonte_tabela = 6.2
        else:
            fonte_tabela = 5.5

        def desenhar_cabecalho_tabela():
            pdf.set_fill_color(r_bg, g_bg, b_bg)
            pdf.set_text_color(r_tx, g_tx, b_tx)
            pdf.set_draw_color(180, 190, 205)
            pdf.set_font("Helvetica", "B", fonte_tabela)
            for c, w in zip(colunas, larguras):
                txt = _ajustar_texto_celula_pdf(pdf, str(c), w)
                pdf.cell(w, 7.5, txt, border=1, align="C", fill=True)
            pdf.ln()

        desenhar_cabecalho_tabela()

        for idx, (_, row) in enumerate(df_formatado.iterrows()):
            if pdf.get_y() > pdf.h - 18:
                pdf.add_page()
                desenhar_cabecalho_tabela()

            is_total = "TOTAL" in str(row.iloc[0]).upper()
            pdf.set_draw_color(185, 195, 210)

            if is_total:
                pdf.set_fill_color(r_bg, g_bg, b_bg)
                pdf.set_text_color(r_tx, g_tx, b_tx)
                pdf.set_font("Helvetica", "B", fonte_tabela)
            else:
                if idx % 2 == 1:
                    pdf.set_fill_color(226, 232, 240)
                else:
                    pdf.set_fill_color(255, 255, 255)
                pdf.set_text_color(15, 23, 42)
                pdf.set_font("Helvetica", "", fonte_tabela)

            for val, w in zip(row.values, larguras):
                txt = _ajustar_texto_celula_pdf(pdf, str(val), w)
                pdf.cell(w, 6.2, txt, border=1, align="C", fill=True)
            pdf.ln()

    return bytes(pdf.output())

def gerar_pptx_consolidado(pacotes_campanhas, titulo_geral="", filtros_resumo="", incluir_capa=True):
    prs = Presentation()
    SLIDE_W = 13.333
    SLIDE_H = 7.5
    MARGEM_X = 0.35
    MARGEM_TOP = 0.25
    MARGEM_BOTTOM = 0.25
    LARGURA_UTIL = SLIDE_W - (2 * MARGEM_X)

    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank_layout = prs.slide_layouts[6]

    def add_banner_slide(slide, titulo_banner, subtitulo_banner, rgb_bg, rgb_tx):
        banner = slide.shapes.add_shape(1, Inches(MARGEM_X), Inches(MARGEM_TOP), Inches(LARGURA_UTIL), Inches(0.82))
        banner.fill.solid()
        banner.fill.fore_color.rgb = RGBColor(*rgb_bg)
        banner.line.fill.background()

        tf = banner.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.1)
        tf.margin_right = Inches(0.1)

        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = str(titulo_banner)
        r1.font.name = "Arial"
        r1.font.size = Pt(17)
        r1.font.bold = True
        r1.font.color.rgb = RGBColor(*rgb_tx)

        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = str(subtitulo_banner)
        r2.font.name = "Arial"
        r2.font.size = Pt(9.5)
        r2.font.color.rgb = RGBColor(*rgb_tx)

    if incluir_capa and len(pacotes_campanhas) > 1:
        slide_capa = prs.slides.add_slide(blank_layout)
        cab_capa = titulo_geral if titulo_geral else "Caderno Consolidado de Campanhas"
        sub_capa = f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        if filtros_resumo:
            sub_capa += f"  |  {filtros_resumo}"
        add_banner_slide(slide_capa, cab_capa, sub_capa, (30, 41, 59), (255, 255, 255))

        tx_box = slide_capa.shapes.add_textbox(Inches(MARGEM_X), Inches(1.22), Inches(LARGURA_UTIL), Inches(0.42))
        p_lbl = tx_box.text_frame.paragraphs[0]
        r_lbl = p_lbl.add_run()
        r_lbl.text = f"Campanhas incluídas nesta apresentação ({len(pacotes_campanhas)}):"
        r_lbl.font.name = "Arial"
        r_lbl.font.size = Pt(13)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = RGBColor(30, 41, 59)

        y_pos = 1.72
        for idx, pac in enumerate(pacotes_campanhas[:12], start=1):
            r_m, g_m, b_m = hex_para_rgb(pac["cor_fundo"])
            faixa = slide_capa.shapes.add_shape(1, Inches(MARGEM_X), Inches(y_pos), Inches(0.12), Inches(0.38))
            faixa.fill.solid()
            faixa.fill.fore_color.rgb = RGBColor(r_m, g_m, b_m)
            faixa.line.fill.background()

            card_item = slide_capa.shapes.add_shape(
                1, Inches(MARGEM_X + 0.12), Inches(y_pos), Inches(LARGURA_UTIL - 0.12), Inches(0.38)
            )
            card_item.fill.solid()
            card_item.fill.fore_color.rgb = RGBColor(226, 232, 240) if idx % 2 == 0 else RGBColor(248, 250, 252)
            card_item.line.fill.background()

            tf_i = card_item.text_frame
            tf_i.word_wrap = True
            tf_i.vertical_anchor = MSO_ANCHOR.MIDDLE
            p_i = tf_i.paragraphs[0]
            r_i = p_i.add_run()
            eqs_pac = pac.get("equipes_restritas", [])
            tag_eq = f" [Equipes: {', '.join(eqs_pac)}]" if eqs_pac else ""
            r_i.text = f"  {idx}. {pac['titulo']}{tag_eq}   ({pac['qtd_registros']} participante(s))"
            r_i.font.name = "Arial"
            r_i.font.size = Pt(11.5)
            r_i.font.bold = True
            r_i.font.color.rgb = RGBColor(15, 23, 42)
            y_pos += 0.44

    for pac in pacotes_campanhas:
        titulo = pac["titulo"]
        df_formatado = pac["df_formatado"]
        cor_fundo = pac["cor_fundo"]
        cor_texto = pac["cor_texto"]
        regras = pac.get("regras", "")
        imagens_mecanica = pac.get("imagens_mecanica", [])
        alerta_estrutura = pac.get("alerta_estrutura", "")
        eqs_pac = pac.get("equipes_restritas", [])

        rgb_bg = hex_para_rgb(cor_fundo)
        rgb_tx = hex_para_rgb(cor_texto)

        sub_padrao = f"Atualizado em {datetime.now().strftime('%d/%m/%Y')}"
        if filtros_resumo:
            sub_padrao += f"  |  {filtros_resumo}"
        if eqs_pac:
            sub_padrao += f"  |  Equipes: {', '.join(eqs_pac)}"

        if imagens_mecanica:
            for img_bytes in imagens_mecanica:
                slide_mec = prs.slides.add_slide(blank_layout)
                add_banner_slide(slide_mec, f"{titulo} - Mecânica e Regulamento", sub_padrao, rgb_bg, rgb_tx)
                try:
                    pil_img = Image.open(io.BytesIO(img_bytes))
                    w_px, h_px = pil_img.size
                    aspect = h_px / float(w_px) if w_px else 0.6

                    y_inicio_img = MARGEM_TOP + 0.82 + 0.14
                    area_w = LARGURA_UTIL
                    area_h = (SLIDE_H - MARGEM_BOTTOM) - y_inicio_img

                    img_w = area_w
                    img_h = img_w * aspect
                    if img_h > area_h:
                        img_h = area_h
                        img_w = img_h / aspect

                    x_c = MARGEM_X + (area_w - img_w) / 2.0
                    y_c = y_inicio_img + (area_h - img_h) / 2.0
                    slide_mec.shapes.add_picture(
                        io.BytesIO(img_bytes),
                        Inches(x_c),
                        Inches(y_c),
                        width=Inches(img_w),
                        height=Inches(img_h),
                    )
                except Exception:
                    continue

        colunas = list(df_formatado.columns)
        n_cols = max(1, len(colunas))

        if n_cols <= 6:
            fonte_pt = Pt(10)
            linhas_por_slide = 18
        elif n_cols <= 8:
            fonte_pt = Pt(8.5)
            linhas_por_slide = 16
        elif n_cols <= 11:
            fonte_pt = Pt(7.5)
            linhas_por_slide = 14
        else:
            fonte_pt = Pt(6.5)
            linhas_por_slide = 13

        total_linhas_df = len(df_formatado)
        fatias = [
            df_formatado.iloc[i : i + linhas_por_slide]
            for i in range(0, max(1, total_linhas_df), linhas_por_slide)
        ]

        pesos = []
        for c in colunas:
            c_up = normalizar_texto(c)
            if "VENDEDOR" in c_up:
                pesos.append(2.2)
            elif "EQUIPE" in c_up or "GERENCIA" in c_up:
                pesos.append(1.3)
            elif c_up == "COD":
                pesos.append(0.75)
            else:
                pesos.append(1.0)
        soma_pesos = sum(pesos)
        larguras_in = [(p / soma_pesos) * LARGURA_UTIL for p in pesos]

        for idx_pag, df_fatia in enumerate(fatias):
            slide_res = prs.slides.add_slide(blank_layout)
            sufixo_pag = f" ({idx_pag + 1}/{len(fatias)})" if len(fatias) > 1 else ""
            add_banner_slide(
                slide_res,
                f"{titulo} - Acompanhamento de Resultados{sufixo_pag}",
                sub_padrao,
                rgb_bg,
                rgb_tx,
            )

            y_tabela = MARGEM_TOP + 0.82 + 0.14
            notas_topo = []
            if alerta_estrutura:
                notas_topo.append(f"Nota: {alerta_estrutura}")
            if regras and regras.strip():
                notas_topo.append(f"Regras: {regras.strip()}")

            if notas_topo and idx_pag == 0:
                nota_box = slide_res.shapes.add_textbox(
                    Inches(MARGEM_X), Inches(y_tabela - 0.04), Inches(LARGURA_UTIL), Inches(0.32)
                )
                tf_n = nota_box.text_frame
                tf_n.word_wrap = True
                tf_n.margin_left = Inches(0.04)
                tf_n.margin_right = Inches(0.04)
                p_n = tf_n.paragraphs[0]
                r_n = p_n.add_run()
                r_n.text = " | ".join(notas_topo)
                r_n.font.name = "Arial"
                r_n.font.size = Pt(8.5)
                r_n.font.color.rgb = RGBColor(51, 65, 85)
                y_tabela += 0.32

            n_rows_slide = len(df_fatia) + 1
            altura_max_tabela = (SLIDE_H - MARGEM_BOTTOM) - y_tabela
            altura_linha_in = min(0.32, altura_max_tabela / max(1, n_rows_slide))

            tabela_shape = slide_res.shapes.add_table(
                n_rows_slide,
                n_cols,
                Inches(MARGEM_X),
                Inches(y_tabela),
                Inches(LARGURA_UTIL),
                Inches(altura_linha_in * n_rows_slide),
            )
            tabela = tabela_shape.table

            for col_i, w_in in enumerate(larguras_in):
                tabela.columns[col_i].width = Inches(w_in)
            tabela_shape.width = Inches(LARGURA_UTIL)

            def formatar_celula_pptx(cell, texto_cel, bg_rgb, tx_rgb, negrito=False):
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(*bg_rgb)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_left = Inches(0.03)
                cell.margin_right = Inches(0.03)
                cell.margin_top = Inches(0.02)
                cell.margin_bottom = Inches(0.02)

                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                r = p.add_run()
                r.text = str(texto_cel)
                r.font.name = "Arial"
                r.font.size = fonte_pt
                r.font.bold = negrito
                r.font.color.rgb = RGBColor(*tx_rgb)

            for col_i, col_nome in enumerate(colunas):
                formatar_celula_pptx(
                    tabela.cell(0, col_i),
                    col_nome,
                    rgb_bg,
                    rgb_tx,
                    negrito=True,
                )

            for row_idx, (_, row) in enumerate(df_fatia.iterrows(), start=1):
                is_total = "TOTAL" in str(row.iloc[0]).upper()
                for col_i, val in enumerate(row.values):
                    if is_total:
                        bg_c, tx_c, neg = rgb_bg, rgb_tx, True
                    else:
                        bg_c = (226, 232, 240) if row_idx % 2 == 0 else (255, 255, 255)
                        tx_c = (15, 23, 42)
                        neg = False
                    formatar_celula_pptx(
                        tabela.cell(row_idx, col_i),
                        val,
                        bg_c,
                        tx_c,
                        negrito=neg,
                    )

    buf_pptx = io.BytesIO()
    prs.save(buf_pptx)
    buf_pptx.seek(0)
    return buf_pptx.getvalue()

# ==============================================================================
# MOTOR DE INSIGHTS PADRONIZADOS + CONEXÃO OPCIONAL COM LLM (VIA CONFIG_TOKENS_IA)
# ==============================================================================
MODOS_INSIGHT = [
    "Automático (Padrão Sugerido)",
    "Comparativo (entre 2 colunas)",
    "Melhores (Ranking Top 3)",
    "Faixas de Atingimento (Funil %)",
    "Acumulado / Soma da coluna",
    "Degraus (a cada N)",
    "Cupons / chances de sorteio",
    "Meta com extra (a cada X% acima)",
    "Pela regra de premiação",
]
# chave curta usada pela IA -> índice em MODOS_INSIGHT
ANALISES_IA = {"auto": 0, "comparativo": 1, "ranking": 2, "faixas": 3, "acumulado": 4,
               "degraus": 5, "cupons": 6, "meta_extra": 7, "regra": 8}

def obter_credencial_ia_ativa():
    """
    Lê diretamente de `CONFIG_TOKENS_IA` definido no topo do arquivo.
    Retorna `(provedor, api_key, modelo)` ou `(None, '', '')` se nenhum token foi preenchido.
    """
    pref = str(CONFIG_TOKENS_IA.get("PROVEDOR_PREFERENCIAL", "AUTO")).strip().upper()
    g_key = str(CONFIG_TOKENS_IA.get("GEMINI_API_KEY", "")).strip()
    o_key = str(CONFIG_TOKENS_IA.get("OPENAI_API_KEY", "")).strip()
    c_key = str(CONFIG_TOKENS_IA.get("CLAUDE_API_KEY", "")).strip()

    disponiveis = {
        "GEMINI": ("gemini", g_key, CONFIG_TOKENS_IA.get("GEMINI_MODEL", "gemini-2.5-flash")),
        "OPENAI": ("openai", o_key, CONFIG_TOKENS_IA.get("OPENAI_MODEL", "gpt-4o-mini")),
        "CLAUDE": ("claude", c_key, CONFIG_TOKENS_IA.get("CLAUDE_MODEL", "claude-sonnet-5-5")),
    }

    if pref in disponiveis and disponiveis[pref][1]:
        return disponiveis[pref]

    for chave in ("GEMINI", "OPENAI", "CLAUDE"):
        if disponiveis[chave][1]:
            return disponiveis[chave]

    return None, "", ""

# ==============================================================================
# FATOS DE META x REALIZADO (BASE ÚNICA PARA O INSIGHT PADRÃO E PARA A IA)
# - Calculados só com VENDEDORES (df_bruto_vendedores): gerente/supervisor nunca
#   entram em ranking, destaque ou contagem.
# - A linha consolidada do gestor é usada apenas no "Alerta de conferência".
# ==============================================================================
INSIGHT_TOP_GAP = 5                # vendedores listados na concentração do gap
INSIGHT_TOP_DESTAQUES = 3          # destaques por % atingido
INSIGHT_MAX_NOMES_ZERADOS = 5
INSIGHT_FATOR_META_MINIMA = 0.5    # destaque por % exige meta >= 50% da mediana
INSIGHT_VENDAS_ATE_ONTEM = True    # base com vendas até ontem (não conta o dia de hoje)
FERIADOS_EXTRAS = set()            # ex.: {date(2027, 2, 16)} - Carnaval, Sexta Santa, Corpus Christi, feriados RJ


def _feriados_nacionais_fixos(ano):
    return {
        date(ano, 1, 1), date(ano, 4, 21), date(ano, 5, 1), date(ano, 9, 7),
        date(ano, 10, 12), date(ano, 11, 2), date(ano, 11, 15), date(ano, 11, 20),
        date(ano, 12, 25),
    }


_CACHE_FERIADOS = {}
_CACHE_SEM_EXPEDIENTE = {"mtime": None, "dias": set()}


def _dias_sem_expediente():
    """Períodos cadastrados na ⚙️ (férias coletivas, pontos facultativos...). Saem da conta de dias úteis."""
    try:
        caminho = ARQUIVO_CONFIG_CAMPANHAS
        mtime = os.path.getmtime(caminho) if os.path.exists(caminho) else None
    except Exception:
        return set()
    if _CACHE_SEM_EXPEDIENTE["mtime"] == mtime:
        return _CACHE_SEM_EXPEDIENTE["dias"]
    dias = set()
    try:
        periodos = _carregar_config_campanhas().get("dias_sem_expediente") or []
        for p_se in periodos:
            ini = date.fromisoformat(p_se["inicio"])
            fim = date.fromisoformat(p_se.get("fim") or p_se["inicio"])
            d = ini
            while d <= fim:
                dias.add(d)
                d += timedelta(days=1)
    except Exception:
        pass
    _CACHE_SEM_EXPEDIENTE.update(mtime=mtime, dias=dias)
    return dias


def _feriados_do_ano(ano):
    """Feriados nacionais + estaduais do RJ (Carnaval, Sexta-feira Santa, São Jorge...) pela biblioteca `holidays`.
    Sem a biblioteca instalada, usa só os feriados nacionais de data fixa.
    Feriados municipais e pontos facultativos: incluir em FERIADOS_EXTRAS."""
    if ano not in _CACHE_FERIADOS:
        try:
            import holidays as _lib_feriados
            _CACHE_FERIADOS[ano] = set(_lib_feriados.Brazil(subdiv="RJ", years=ano).keys())
        except Exception:
            _CACHE_FERIADOS[ano] = _feriados_nacionais_fixos(ano)
    return _CACHE_FERIADOS[ano]


def _resumir_datas(datas):
    """[19/12, 22/12, 23/12...] -> '19/12 a 31/12' quando forem dias úteis seguidos."""
    if not datas:
        return ""
    grupos, ini, ant = [], datas[0], datas[0]
    for d in datas[1:]:
        prox_util = ant + timedelta(days=1)
        while prox_util.weekday() >= 5:
            prox_util += timedelta(days=1)
        if d == prox_util:
            ant = d
            continue
        grupos.append((ini, ant))
        ini = ant = d
    grupos.append((ini, ant))
    return ", ".join(a.strftime("%d/%m") if a == b else f"{a.strftime('%d/%m')} a {b.strftime('%d/%m')}" for a, b in grupos)


MESES_NUM_PT = {"JANEIRO": 1, "FEVEREIRO": 2, "MARCO": 3, "ABRIL": 4, "MAIO": 5, "JUNHO": 6, "JULHO": 7,
            "AGOSTO": 8, "SETEMBRO": 9, "OUTUBRO": 10, "NOVEMBRO": 11, "DEZEMBRO": 12}
ORIGENS_VIGENCIA = {"nome": "pelo nome da campanha", "mes": "mês da planilha", "manual": "definida por vocês",
                    "ia": "sugerida pela IA e confirmada"}


class DataVigencia(date):
    """Data de referência da campanha (dia da planilha) que carrega também a vigência da ação.
    Por ser uma date, funciona em todo lugar que já recebia a data; o cálculo de dias úteis lê a vigência."""

    def __new__(cls, ref, inicio, fim, origem="mes"):
        o = date.__new__(cls, ref.year, ref.month, ref.day)
        o.vig_ini, o.vig_fim, o.vig_origem = inicio, fim, origem
        return o

    def __reduce__(self):  # ao ser copiada/serializada vira uma date comum (a vigência só vale em memória)
        return (date, (self.year, self.month, self.day))


def _ultimo_dia_mes(a, m):
    return (date(a, m, 28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)


def _vigencia_pelo_nome(nome, ref):
    """'Novembro e Dezembro' -> 01/11 a 31/12. Mês depois do mês da planilha = ano anterior."""
    n = normalizar_texto(nome or "")
    meses = sorted({v for k_m, v in MESES_NUM_PT.items() if re.search(rf"\b{k_m}\b", n)})
    if not meses:
        return None
    pares = [(ref.year if m <= ref.month else ref.year - 1, m) for m in meses]
    pares.sort()
    return date(pares[0][0], pares[0][1], 1), _ultimo_dia_mes(*pares[-1])


def _data_iso(v):
    try:
        return date.fromisoformat(str(v)[:10])
    except Exception:
        return None


def vigencia_campanha(nome, ref, cfg=None):
    """(início, fim, origem). Ordem: configuração salva > nome da campanha > mês da planilha."""
    vig = (cfg or {}).get("vigencia") or {}
    ini, fim = _data_iso(vig.get("inicio")), _data_iso(vig.get("fim"))
    if ini and fim and ini <= fim:
        return ini, fim, vig.get("origem") if vig.get("origem") in ORIGENS_VIGENCIA else "manual"
    pelo_nome = _vigencia_pelo_nome(nome, ref)
    if pelo_nome:
        return pelo_nome[0], pelo_nome[1], "nome"
    return date(ref.year, ref.month, 1), _ultimo_dia_mes(ref.year, ref.month), "mes"


def data_base_campanha(nome, ref, cfg=None):
    if cfg is None:
        try:
            cfg = _carregar_config_campanhas()["campanhas"].get(nome) or {}
        except Exception:
            cfg = {}
    ini, fim, origem = vigencia_campanha(nome, ref, cfg)
    return DataVigencia(ref, ini, fim, origem)


def _periodo_ritmo(ref):
    if getattr(ref, "vig_ini", None) and getattr(ref, "vig_fim", None):
        return ref.vig_ini, ref.vig_fim
    return date(ref.year, ref.month, 1), _ultimo_dia_mes(ref.year, ref.month)


def _rotulo_periodo(ref):
    """'do mês' quando a vigência é o mês da data; senão 'do período'."""
    ini, fim = _periodo_ritmo(ref or date.today())
    return "do mês" if (ini.day == 1 and fim == _ultimo_dia_mes(ini.year, ini.month)) else "do período"


def situacao_vigencia(ref):
    """'antes' | 'durante' | 'encerrada' em relação ao dia da planilha."""
    ini, fim = _periodo_ritmo(ref)
    hoje = date(ref.year, ref.month, ref.day)
    return "antes" if hoje < ini else ("encerrada" if hoje > fim else "durante")


def feriados_considerados_no_mes(data_ref=None):
    ref = data_ref or date.today()
    ini, fim = _periodo_ritmo(ref)
    anos = set(range(ini.year, fim.year + 1))
    todos = set(FERIADOS_EXTRAS) | _dias_sem_expediente()
    for a in anos:
        todos |= _feriados_do_ano(a)
    return sorted(d for d in todos if ini <= d <= fim and d.weekday() < 5)


def calcular_ritmo_dias_uteis(data_ref=None):
    """Retorna (dias_uteis_do_periodo, dias_uteis_decorridos). Período = vigência da campanha (ou o mês da data)."""
    ref = data_ref or date.today()
    inicio, ultimo_dia = _periodo_ritmo(ref)
    feriados = set(FERIADOS_EXTRAS) | _dias_sem_expediente()
    for a in range(inicio.year, ultimo_dia.year + 1):
        feriados |= _feriados_do_ano(a)
    uteis = []
    d = inicio
    while d <= ultimo_dia:
        if d.weekday() < 5 and d not in feriados:
            uteis.append(d)
        d += timedelta(days=1)
    limite = date(ref.year, ref.month, ref.day) - timedelta(days=1) if INSIGHT_VENDAS_ATE_ONTEM else date(ref.year, ref.month, ref.day)
    decorridos = sum(1 for x in uteis if x <= limite)
    return len(uteis), decorridos


SINONIMOS_REALIZADO = ("POSITIV", "VENDA", "VENDID", "FATUR", "CUPO", "QTD", "QUANTIDADE", "VOLUME", "RESULTADO")
NAO_SAO_REALIZADO = ("META", "GAP", "PREMI", "RANK", "POSICAO", "FALTA", "OBJETIVO", "PROJE")


def _detectar_colunas_meta_realizado(df, cols_num):
    """Par META/REALIZADO. Sem coluna 'REALIZADO', aceita sinônimos ao lado de uma META
    (ex.: POSITIVAÇÃO, VENDA, FATURAMENTO, CUPONS, QTD)."""
    col_meta, col_real = None, None
    candidatos = []
    for c in cols_num:
        if c not in df.columns or tipo_coluna(c, df[c]) == "pct":
            continue
        n = normalizar_texto(c)
        if col_meta is None and "META" in n:
            col_meta = c
        elif col_real is None and "REALIZ" in n:
            col_real = c
        elif not any(x in n for x in NAO_SAO_REALIZADO) and any(x in n for x in SINONIMOS_REALIZADO):
            candidatos.append(c)
    if col_meta and not col_real and candidatos:
        col_real = candidatos[0]
    return col_meta, col_real


_UNIDADE_CAMPANHA = {"valor": ""}  # unidade definida na ⚙️ para a campanha em processamento


def _rotulo_unidade(nome_coluna):
    n = normalizar_texto(nome_coluna)
    forcada = _UNIDADE_CAMPANHA.get("valor") or ""
    if forcada and forcada.strip().upper() not in ("R$", "RS", "REAIS") and not re.search(r"PREMI|%|PERC", n + str(nome_coluna)):
        return forcada
    if re.search(r"\b(UN|UNID|UNIDADE|UNIDADES)\b", n):
        return "un"
    if re.search(r"\b(CX|CAIXA|CAIXAS)\b", n):
        return "cx"
    if "CUPO" in n:
        return "cupons"
    return ""


def _fmt_pct_1(v):
    return f"{v:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".") + "%"


def _fmt_qtd(v, tipo, unidade):
    if tipo == "moeda":
        return formatar_valor_unico(v, "moeda")
    if abs(v - round(v)) < 1e-9:
        txt = formatar_valor_unico(round(v), "int")
    else:
        txt = formatar_valor_unico(v, "dec")
    return f"{txt} {unidade}".strip()


def _fmt_num_curto(v):
    if v is None:
        return ""
    if abs(v - round(v)) < 1e-9:
        return formatar_valor_unico(round(v), "int")
    return f"{v:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _corte_mecanica_pct(regras):
    """Menor % de meta que dá prêmio pela mecânica lida (só faixas por % da meta e confiança não baixa)."""
    if not regras or regras.get("confianca") == "baixa" or regras.get("base_faixas") != "percentual_meta":
        return None
    minimos = [f["minimo"] for f in (regras.get("faixas") or []) if f.get("minimo") is not None]
    return min(minimos) if minimos else None


def _fatos_faixas_mecanica(com_meta, nomeaveis, regras, t, fq, tipo_real):
    """Faixas lidas da arte (IA) aplicadas em Python. Só entra quando o usuário pede insight com IA."""
    if not regras or regras.get("confianca") == "baixa":
        return []
    base = regras.get("base_faixas")
    faixas = sorted([f for f in (regras.get("faixas") or []) if f.get("minimo") is not None], key=lambda f: f["minimo"])
    if base not in ("percentual_meta", "quantidade") or not faixas or com_meta.empty:
        return []

    eh_pct = base == "percentual_meta"
    un_p = regras.get("unidade_premio") or "R$"

    def rotulo(f):
        return f"{_fmt_num_curto(f['minimo'])}%" if eh_pct else fq(f["minimo"])

    def fmt_premio(v):
        return formatar_valor_unico(v, "moeda") if un_p == "R$" else f"{_fmt_num_curto(v)} {un_p}"

    def valor(r):
        return r["_pct"] if eh_pct else r["_real"]

    def faixa_atual(v):
        atual = None
        for f in faixas:
            if v >= f["minimo"]:
                atual = f
        return atual

    registros = com_meta.to_dict("records")
    n = len(registros)
    por_vend = [faixa_atual(valor(r)) for r in registros]
    garantidos = [f for f in por_vend if f]
    premio_por_vendedor = regras.get("premio_por") == "vendedor" and all(f.get("premio") is not None for f in faixas)
    total_premio = sum(float(f["premio"]) for f in garantidos) if premio_por_vendedor else 0.0

    linhas = []
    if len(faixas) == 1:
        f = faixas[0]
        txt = (
            f"<strong>Pela mecânica (ganha quem atinge {rotulo(f)}{' da meta' if eh_pct else ''}):</strong> "
            f"{len(garantidos)} de {n} vendedor(es) já garantido(s)"
        )
        if total_premio > 0:
            txt += f" ({fmt_premio(total_premio)})"
        if garantidos:
            linhas.append(txt + ".")
    else:
        partes = []
        for f in faixas:
            qtd = sum(1 for g in por_vend if g is f)
            if not qtd:
                continue
            p = f"{rotulo(f)} → {qtd} vendedor(es)"
            if premio_por_vendedor:
                p += f" ({fmt_premio(qtd * float(f['premio']))})"
            partes.append(p)
        if partes:
            txt = "<strong>Por faixa de premiação:</strong> " + " · ".join(partes) + "."
            if total_premio > 0:
                txt += f" Já garantido: {fmt_premio(total_premio)}."
            linhas.append(txt)

    # Mais perto de ganhar: quem já está a pelo menos 80% do próximo corte
    proximos = []
    for r in nomeaveis.to_dict("records"):
        v = valor(r)
        prox = next((f for f in faixas if v < f["minimo"]), None)
        if not prox or prox["minimo"] <= 0:
            continue
        progresso = v / prox["minimo"] * 100
        if progresso < 80:
            continue
        alvo = r["_meta"] * prox["minimo"] / 100.0 if eh_pct else prox["minimo"]
        falta = alvo - r["_real"]
        if tipo_real != "moeda":
            falta = float(math.ceil(falta - 1e-9))
        if falta <= 0:
            continue
        atual_txt = _fmt_pct_1(v) if eh_pct else fq(v)
        proximos.append((progresso, f"{html.escape(r['_nome'])}: {atual_txt} (precisa de {rotulo(prox)}; faltam {fq(falta)})"))
    if proximos:
        proximos.sort(key=lambda x: -x[0])
        linhas.append("<strong>Mais perto de ganhar:</strong> " + "; ".join(t for _, t in proximos[:INSIGHT_TOP_GAP]) + ".")
    return linhas


# ==============================================================================
# CAMPANHAS COM MAIS DE UM INDICADOR (EX.: FATURAMENTO + POSITIVAÇÃO)
# ==============================================================================
REGRAS_GANHO = {
    "todos": "Precisa bater todos os indicadores",
    "qualquer": "Basta bater um indicador",
    "principal": "Só o indicador principal",
}
_PADROES_PAPEL_COLUNA = [
    ("pct", r"\bPERCENTUAL\b|\bATINGIMENTO\b|\bATING\b|%"),
    ("gap", r"\bGAP\b|\bFALTA\b"),
    ("real", r"\bREALIZAD[OA]S?\b|\bREAL\b"),
    ("meta", r"\bMETAS?\b"),
]


def detectar_indicadores(df, cols_num):
    """Agrupa colunas por indicador pelo nome: 'FATURAMENTO META', 'FATURAMENTO REALIZADO', ...
    Retorna lista de {nome, meta, real, pct, gap}. Com 1 indicador só, devolve o par META/REALIZADO de sempre."""
    grupos = {}
    for c in cols_num:
        if c not in df.columns:
            continue
        n = normalizar_texto(c)
        for papel_c, padrao in _PADROES_PAPEL_COLUNA:
            if re.search(padrao, n):
                prefixo = re.sub(padrao, " ", n)
                prefixo = re.sub(r"\bTOTAL\b", " ", prefixo)
                prefixo = re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9 ]", " ", prefixo)).strip()
                exib = re.sub(padrao, " ", str(c).upper(), flags=re.IGNORECASE)
                exib = re.sub(r"\bTOTAL\b", " ", exib)
                exib = re.sub(r"\s+", " ", exib).strip(" -_")
                g = grupos.setdefault(prefixo, {"_exib": exib})
                g.setdefault(papel_c, c)
                break
    indicadores = []
    for prefixo, g in grupos.items():
        if not prefixo or "meta" not in g or "real" not in g:
            continue
        if tipo_coluna(g["meta"], df[g["meta"]]) == "pct" or tipo_coluna(g["real"], df[g["real"]]) == "pct":
            continue
        indicadores.append({
            "nome": g["_exib"].title(),
            "meta": g["meta"], "real": g["real"], "pct": g.get("pct"), "gap": g.get("gap"),
        })
    if len(indicadores) >= 2:
        return indicadores
    col_meta, col_real = _detectar_colunas_meta_realizado(df, cols_num)
    if col_meta and col_real:
        return [{"nome": "", "meta": col_meta, "real": col_real, "pct": None, "gap": None}]
    return []


def _par_meta_real_da_pct(col_pct, indicadores, col_meta_padrao, col_real_padrao):
    for ind in indicadores or []:
        if ind.get("pct") == col_pct:
            return ind["meta"], ind["real"]
    return col_meta_padrao, col_real_padrao


def _rotular_linha_indicador(linha, nome_ind):
    """'<strong>Resultado:</strong> ...' -> '<strong>Resultado · Faturamento:</strong> ...'"""
    return re.sub(r"^<strong>([^<]*?)(:?)</strong>", lambda m: f"<strong>{m.group(1)} · {html.escape(nome_ind)}{m.group(2)}</strong>", linha, count=1)


def _fatos_combinados(pac, papel, indicadores, principal, regra):
    df = pac.get("df_bruto_vendedores")
    if df is None or df.empty:
        return []

    def txt_col(col, vazio=""):
        return (df[col].fillna("").astype(str).str.strip().replace("", vazio) if col in df.columns
                else pd.Series([vazio] * len(df), index=df.index))

    nomes = txt_col("VENDEDOR").apply(extrair_nome_pessoa_limpo)
    vago = txt_col("VENDEDOR").apply(lambda x: "VAGO" in normalizar_texto(x))
    eq = txt_col("EQUIPE", "Sem equipe")
    ger = txt_col("GERENCIA", "Sem gerência")

    metas, reais = {}, {}
    for ind in indicadores:
        metas[ind["nome"]] = extrair_serie_numerica(df[ind["meta"]]).fillna(0.0)
        reais[ind["nome"]] = extrair_serie_numerica(df[ind["real"]]).fillna(0.0)
    aplicavel = {k: metas[k] > 0 for k in metas}
    bateu = {k: aplicavel[k] & (reais[k] >= metas[k]) for k in metas}
    participa = pd.concat(list(aplicavel.values()), axis=1).any(axis=1)
    if not participa.any():
        return []

    if regra == "qualquer":
        ganha = pd.concat(list(bateu.values()), axis=1).any(axis=1)
    elif regra == "principal":
        ganha = bateu[principal["nome"]]
    else:
        ganha = pd.concat([bateu[k] | ~aplicavel[k] for k in metas], axis=1).all(axis=1) & participa

    n = int(participa.sum())
    nomes_ind = [ind["nome"] for ind in indicadores]
    linhas = []
    bateu_algum = pd.concat(list(bateu.values()), axis=1).any(axis=1) & participa
    if not bateu_algum.any():
        pass  # ninguém bateu nenhum indicador: a linha "Combinado" não diz nada
    elif len(nomes_ind) == 2:
        a, b = nomes_ind
        ambos = int((bateu[a] & bateu[b] & participa).sum())
        so_a = int((bateu[a] & ~bateu[b] & participa).sum())
        so_b = int((bateu[b] & ~bateu[a] & participa).sum())
        nenhum = n - ambos - so_a - so_b
        linhas.append(
            f"<strong>Combinado ({html.escape(a)} + {html.escape(b)}):</strong> "
            + " · ".join(
                p_txt for qtd, p_txt in (
                    (ambos, f"{ambos} bateram os dois"),
                    (so_a, f"{so_a} só {html.escape(a)}"),
                    (so_b, f"{so_b} só {html.escape(b)}"),
                    (nenhum, f"{nenhum} nenhum"),
                ) if qtd
            )
            + f" (de {n} vendedores com meta)."
        )
    else:
        todos_b = int((pd.concat(list(bateu.values()), axis=1).all(axis=1) & participa).sum())
        algum = int((pd.concat(list(bateu.values()), axis=1).any(axis=1) & participa).sum())
        linhas.append(
            f"<strong>Combinado ({' + '.join(html.escape(x) for x in nomes_ind)}):</strong> {todos_b} bateram todos · "
            f"{algum - todos_b} bateram parte · {n - algum} nenhum (de {n} vendedores com meta)."
        )

    regra_txt = {"todos": "precisa bater todos", "qualquer": "basta bater um",
                 "principal": f"só {principal['nome']}"}.get(regra, "precisa bater todos")
    txt_regra = f"<strong>Pela regra da campanha ({html.escape(regra_txt)}):</strong> {int((ganha & participa).sum())} de {n} vendedores já garantidos"
    if papel == "TRADE":
        cont = ger[ganha & participa].value_counts()
        if not cont.empty:
            txt_regra += " (" + " · ".join(f"{html.escape(g)} {int(c)}" for g, c in cont.items()) + ")"
    if int((ganha & participa).sum()):
        linhas.append(txt_regra + ".")

    pcts = {k: (reais[k] / metas[k].where(metas[k] > 0)) * 100 for k in metas}
    tabela_pct = pd.DataFrame(pcts)
    if regra == "qualquer":
        score = tabela_pct.max(axis=1)
    elif regra == "principal":
        score = tabela_pct[principal["nome"]]
    else:
        score = tabela_pct.min(axis=1)
    cand = score[participa & ~ganha & ~vago & (score > 0)].sort_values(ascending=False).head(INSIGHT_TOP_GAP)
    if not cand.empty:
        itens = []
        for idx in cand.index:
            partes = " · ".join(
                f"{html.escape(k)} {_fmt_pct_1(tabela_pct.at[idx, k])}"
                for k in nomes_ind if pd.notna(tabela_pct.at[idx, k])
            )
            ident = f" - {html.escape(eq[idx])}" if papel == "TRADE" else ""
            itens.append(f"{html.escape(nomes[idx])}{ident} ({partes})")
        linhas.append("<strong>Mais perto de ganhar:</strong> " + "; ".join(itens) + ".")
    return linhas


MARCADOR_SUBTITULO = "§"  # item que começa com este marcador é um subtítulo dentro da seção da campanha


def _li_insight(item, estilo_li):
    if str(item).startswith(MARCADOR_SUBTITULO):
        return (
            '<li style="list-style:none; margin:10px 0 4px -18px; font-weight:bold; '
            'font-size:13.5px; color:#0f172a; border-bottom:1px solid #e2e8f0; padding-bottom:2px;">'
            f"{html.escape(str(item)[len(MARCADOR_SUBTITULO):])}</li>"
        )
    return f'<li style="{estilo_li}">{item}</li>'


def calcular_fatos_campanha(pac, papel, data_ref=None, regras=None, cfg_indicadores=None):
    """Um indicador: fatos de sempre. Vários: principal completo + outros resumidos + combinado pela regra."""
    df_v = pac.get("df_bruto_vendedores")
    cols_num = pac.get("cols_num", [])
    if df_v is None or df_v.empty or not cols_num:
        return []
    cfg_ind_m = cfg_indicadores or {}
    manual = [
        m for m in (cfg_ind_m.get("manual") or [])
        if m.get("meta") in df_v.columns and m.get("real") in df_v.columns and m.get("meta") != m.get("real")
    ]
    if manual:
        inds = [
            {"nome": (m.get("nome") or str(m["real"]).title()).strip(), "meta": m["meta"], "real": m["real"], "pct": None, "gap": None}
            for m in manual
        ]
    else:
        inds = detectar_indicadores(df_v, cols_num)
    if not inds:
        return []
    if len(inds) == 1:
        return calcular_fatos_meta_realizado(
            pac, papel, data_ref=data_ref, regras=regras,
            col_meta_forcada=inds[0]["meta"], col_real_forcada=inds[0]["real"],
        )

    cfg_ind = cfg_indicadores or {}
    escolhidos = [i for i in inds if i["nome"] in (cfg_ind.get("selecionados") or [])] or inds
    principal = next((i for i in escolhidos if i["nome"] == cfg_ind.get("principal")), escolhidos[0])
    regra = cfg_ind.get("regra") if cfg_ind.get("regra") in REGRAS_GANHO else "todos"

    # Visão combinada primeiro (só o que tiver conteúdo), depois um bloco por indicador com subtítulo
    combinados = _fatos_combinados(pac, papel, escolhidos, principal, regra) if len(escolhidos) >= 2 else []
    saida = []
    if combinados:
        saida.append(MARCADOR_SUBTITULO + "Visão combinada dos indicadores")
        saida.extend(combinados)

    saida.append(MARCADOR_SUBTITULO + f"{principal['nome']} (indicador principal)")
    saida.extend(calcular_fatos_meta_realizado(
        pac, papel, data_ref=data_ref, regras=regras,
        col_meta_forcada=principal["meta"], col_real_forcada=principal["real"],
    ))
    for ind in escolhidos:
        if ind is principal:
            continue
        linhas_ind = [
            l for l in calcular_fatos_meta_realizado(
                pac, papel, data_ref=data_ref, regras=None,
                col_meta_forcada=ind["meta"], col_real_forcada=ind["real"],
            )
            if re.match(r"<strong>(Resultado|Ritmo|Atingimento individual|Destaques|Gerências por|Equipes por)", l)
        ]
        if linhas_ind:
            saida.append(MARCADOR_SUBTITULO + ind["nome"])
            saida.extend(linhas_ind)
    return saida


def _calcular_fatos_trade(pac, data_ref=None, regras=None, col_meta_forcada=None, col_real_forcada=None):
    """Visão Trade (página sem filtros): tudo aberto por gerência/equipe, sem número solto."""
    df_v = pac.get("df_bruto_vendedores", pd.DataFrame())
    cols_num = pac.get("cols_num", [])
    if df_v is None or df_v.empty or not cols_num:
        return []
    if col_meta_forcada and col_real_forcada:
        col_meta, col_real = col_meta_forcada, col_real_forcada
    else:
        col_meta, col_real = _detectar_colunas_meta_realizado(df_v, cols_num)
    if not col_meta or not col_real:
        return []
    tipo_real = tipo_coluna(col_real, df_v[col_real])
    unidade = _rotulo_unidade(col_real)

    def fq(v):
        return _fmt_qtd(v, tipo_real, unidade)

    def txt_col(col):
        return (base[col].fillna("").astype(str).str.strip() if col in base.columns
                else pd.Series([""] * len(base), index=base.index))

    base = df_v.copy()
    base["_meta"] = extrair_serie_numerica(base[col_meta]).fillna(0.0)
    base["_real"] = extrair_serie_numerica(base[col_real]).fillna(0.0)
    nomes_brutos = txt_col("VENDEDOR")
    base["_nome"] = nomes_brutos.apply(extrair_nome_pessoa_limpo)
    base["_vago"] = nomes_brutos.apply(lambda x: "VAGO" in normalizar_texto(x))
    base["_ger"] = txt_col("GERENCIA").replace("", "Sem gerência")
    base["_eq"] = txt_col("EQUIPE").replace("", "Sem equipe")

    meta_tot = float(base["_meta"].sum())
    real_tot = float(base["_real"].sum())
    if meta_tot <= 0:
        return []
    pct_tot = real_tot / meta_tot * 100
    gap_tot = max(meta_tot - real_tot, 0.0)

    com_meta = base[base["_meta"] > 0].copy()
    com_meta["_pct"] = com_meta["_real"] / com_meta["_meta"] * 100
    com_meta["_gap"] = (com_meta["_meta"] - com_meta["_real"]).clip(lower=0)
    nomeaveis = com_meta[~com_meta["_vago"]]

    def por_gerencia(mascara):
        """'GER SAO PAULO 3 · GER RECIFE 14' a partir de uma máscara de vendedores com meta."""
        cont = com_meta[mascara].groupby("_ger").size().sort_values(ascending=False)
        return " · ".join(f"{html.escape(str(g))} {int(n)}" for g, n in cont.items() if n > 0)

    linhas = []
    n_ger = base["_ger"].nunique()

    # 1) Resultado da empresa
    if gap_tot > 0:
        linhas.append(
            f"<strong>Resultado da empresa ({n_ger} gerências):</strong> {fq(real_tot)} realizados de "
            f"{fq(meta_tot)} de meta (<strong>{_fmt_pct_1(pct_tot)}</strong>); faltam <strong>{fq(gap_tot)}</strong>."
        )
    else:
        linhas.append(
            f"<strong>Resultado da empresa ({n_ger} gerências):</strong> total acima da meta - "
            f"{fq(real_tot)} realizados de {fq(meta_tot)} (<strong>{_fmt_pct_1(pct_tot)}</strong>)."
        )

    # 2) Ritmo
    du_total, du_dec = calcular_ritmo_dias_uteis(data_ref)
    if du_total > 0 and du_dec > 0 and gap_tot > 0:
        projecao = real_tot / du_dec * du_total
        if tipo_real != "moeda":
            projecao = float(round(projecao))
        proj_pct = projecao / meta_tot * 100
        du_rest = du_total - du_dec
        txt = (
            f"<strong>Ritmo:</strong> {du_dec} de {du_total} dias úteis decorridos "
            f"({_fmt_pct_1(du_dec / du_total * 100)} {_rotulo_periodo(data_ref)}) e {_fmt_pct_1(pct_tot)} da meta realizada. "
            f"No ritmo atual, {'a meta é batida' if proj_pct >= 100 else 'a meta não é batida'}: "
            f"projeção de <strong>{fq(projecao)} ({_fmt_pct_1(proj_pct)} da meta)</strong>."
        )
        if du_rest > 0:
            nec = gap_tot / du_rest
            nec_txt = formatar_valor_unico(nec, "moeda") if tipo_real == "moeda" else f"{_fmt_pct_1(nec)[:-1]} {unidade}".strip()
            txt += f" Necessário: {nec_txt} por dia útil nos {du_rest} dias úteis restantes."
            txt += _quebra_necessario_por_grupo(
                {"com_meta": com_meta, "fq": fq, "tipo_real": tipo_real, "unidade": unidade}, "TRADE", du_dec, du_rest)
        linhas.append(txt)

    # 3) Ranking e resumo de cada gerência (com melhor/pior equipe)
    grp = com_meta.groupby("_ger").agg(meta=("_meta", "sum"), real=("_real", "sum"))
    grp = grp[grp["meta"] > 0]
    if not grp.empty:
        grp["pct"] = grp["real"] / grp["meta"] * 100
        grp = grp.sort_values("pct", ascending=False)
        if len(grp) >= 2:
            linhas.append(
                "<strong>Gerências por % da meta:</strong> "
                + " · ".join(f"{html.escape(str(g))} {_fmt_pct_1(r['pct'])}" for g, r in grp.iterrows()) + "."
            )
        for g, r in grp.iterrows():
            txt_g = (
                f"<strong>{html.escape(str(g))}:</strong> {fq(r['real'])} de {fq(r['meta'])} "
                f"({_fmt_pct_1(r['pct'])})"
            )
            eqs = com_meta[com_meta["_ger"] == g].groupby("_eq").agg(meta=("_meta", "sum"), real=("_real", "sum"))
            eqs = eqs[eqs["meta"] > 0]
            if len(eqs) >= 2:
                eqs["pct"] = eqs["real"] / eqs["meta"] * 100
                eqs = eqs.sort_values("pct", ascending=False)
                txt_g += (
                    f" · melhor equipe: {html.escape(str(eqs.index[0]))} ({_fmt_pct_1(eqs['pct'].iloc[0])})"
                    f" · pior equipe: {html.escape(str(eqs.index[-1]))} ({_fmt_pct_1(eqs['pct'].iloc[-1])})"
                )
            elif len(eqs) == 1:
                txt_g += f" · equipe única: {html.escape(str(eqs.index[0]))}"
            linhas.append(txt_g + ".")

    # 4) Atingimento individual aberto por gerência (corte da mecânica quando lida; senão 100%)
    corte = _corte_mecanica_pct(regras) or 100.0
    corte_txt = f"{_fmt_num_curto(corte)}%"
    rot_corte = f" (corte da mecânica: {corte_txt})" if corte != 100.0 else ""
    if not com_meta.empty:
        bateu = com_meta["_pct"] >= corte
        faixa80 = (com_meta["_pct"] >= 80) & ~bateu
        zerado = com_meta["_real"] <= 0
        n_vend = len(com_meta)
        tot_ger = com_meta.groupby("_ger").size()
        bat_ger = com_meta[bateu].groupby("_ger").size()
        abertura = " · ".join(
            f"{html.escape(str(g))} {int(bat_ger.get(g, 0))} de {int(n)}"
            for g, n in tot_ger.sort_values(ascending=False).items() if int(bat_ger.get(g, 0))
        )
        partes_at = []
        if bateu.any():
            partes_at.append(f"<strong>Atingiram {corte_txt}:</strong> {int(bateu.sum())} ({abertura})")
        if faixa80.any():
            partes_at.append(f"<strong>{'Perto da meta' if corte == 100.0 else 'Perto do corte'} (80% ou mais):</strong> {int(faixa80.sum())} ({por_gerencia(faixa80)})")
        if zerado.any():
            partes_at.append(f"<strong>Sem venda:</strong> {int(zerado.sum())} ({por_gerencia(zerado)})")
        if partes_at:
            linhas.append(
                f"<strong>Atingimento individual{rot_corte}</strong> — {n_vend} vendedores com meta:<br>"
                + "<br>".join(f"&nbsp;&nbsp;&bull; {p_at}" for p_at in partes_at)
            )

        if gap_tot <= 0 and not bateu.all():
            linhas.append(
                f"<strong>Atenção:</strong> a meta total da empresa foi superada, mas {int((~bateu).sum())} "
                f"vendedores com meta seguem abaixo de {_fmt_num_curto(corte)}% ({por_gerencia(~bateu)})."
            )

    # 5) Foco por equipe (onde está o que falta)
    if gap_tot > 0 and not com_meta.empty:
        gaps_eq = com_meta.groupby(["_eq", "_ger"])["_gap"].sum().sort_values(ascending=False)
        gaps_eq = gaps_eq[gaps_eq > 0].head(INSIGHT_TOP_GAP)
        soma_gaps = float(com_meta["_gap"].sum()) or gap_tot
        if not gaps_eq.empty:
            itens = [
                f"<strong>{html.escape(str(eq))}</strong> ({html.escape(str(ger))}): faltam {fq(v)} - "
                f"representam {_fmt_pct_1(v / soma_gaps * 100)} de tudo o que falta na empresa"
                for (eq, ger), v in gaps_eq.items()
            ]
            linhas.append(
                "<strong>Foco — equipes onde mais falta para os vendedores baterem a meta:</strong><br>"
                + "<br>".join(f"&nbsp;&nbsp;&bull; {i}" for i in itens)
            )

    # 6) Concentração (gerência e pessoa)
    if real_tot > 0:
        real_ger = base.groupby("_ger")["_real"].sum().sort_values(ascending=False)
        if len(real_ger) >= 2 and float(real_ger.iloc[0]) / real_tot >= 0.6:
            linhas.append(
                f"<strong>Concentração:</strong> {html.escape(str(real_ger.index[0]))} responde por "
                f"{_fmt_pct_1(float(real_ger.iloc[0]) / real_tot * 100)} do realizado da empresa."
            )
        top = base[~base["_vago"]].nlargest(1, "_real")
        if not top.empty and float(top["_real"].iloc[0]) / real_tot >= 0.5:
            r = top.iloc[0]
            linhas.append(
                f"<strong>Concentração:</strong> {html.escape(r['_nome'])} ({html.escape(r['_eq'])} / "
                f"{html.escape(r['_ger'])}) responde por {_fmt_pct_1(float(r['_real']) / real_tot * 100)} do realizado da empresa."
            )

    # 7) Destaques individuais, sempre com equipe e gerência
    if len(com_meta) > 1 and not nomeaveis.empty:
        meta_min = float(com_meta["_meta"].median()) * INSIGHT_FATOR_META_MINIMA
        cand = nomeaveis[(nomeaveis["_meta"] >= meta_min) & (nomeaveis["_real"] > 0)]
        top3 = cand.sort_values(["_pct", "_real"], ascending=False).head(INSIGHT_TOP_DESTAQUES)
        if not top3.empty:
            linhas.append(
                "<strong>Destaques (% da meta):</strong> "
                + "; ".join(
                    f"{html.escape(r['_nome'])} - {html.escape(r['_eq'])} / {html.escape(r['_ger'])} ({_fmt_pct_1(r['_pct'])})"
                    for r in top3.to_dict("records")
                ) + "."
            )

    # 8) Faixas da mecânica (nomes com equipe)
    nomeaveis_id = nomeaveis.assign(_nome=nomeaveis["_nome"] + " - " + nomeaveis["_eq"])
    linhas.extend(_fatos_faixas_mecanica(com_meta, nomeaveis_id, regras, html.escape(pac.get("titulo", "")), fq, tipo_real))

    return linhas


def calcular_fatos_meta_realizado(pac, papel, data_ref=None, regras=None, col_meta_forcada=None, col_real_forcada=None):
    """Gera as linhas (HTML) de fatos de uma campanha para GERENTE/SUPERVISOR (e TRADE na página).
    Retorna [] quando a campanha não tem colunas de META e REALIZADO."""
    if papel == "TRADE":
        return _calcular_fatos_trade(pac, data_ref=data_ref, regras=regras,
                                     col_meta_forcada=col_meta_forcada, col_real_forcada=col_real_forcada)
    df_v = pac.get("df_bruto_vendedores", pd.DataFrame())
    cols_num = pac.get("cols_num", [])
    if df_v is None or df_v.empty or not cols_num:
        return []

    if col_meta_forcada and col_real_forcada:
        col_meta, col_real = col_meta_forcada, col_real_forcada
    else:
        col_meta, col_real = _detectar_colunas_meta_realizado(df_v, cols_num)
    if not col_meta or not col_real:
        return []

    tipo_real = tipo_coluna(col_real, df_v[col_real])
    unidade = _rotulo_unidade(col_real)

    def fq(v):
        return _fmt_qtd(v, tipo_real, unidade)

    base = df_v.copy()
    base["_meta"] = extrair_serie_numerica(base[col_meta]).fillna(0.0)
    base["_real"] = extrair_serie_numerica(base[col_real]).fillna(0.0)
    nomes_brutos = (
        base["VENDEDOR"].astype(str) if "VENDEDOR" in base.columns
        else pd.Series([""] * len(base), index=base.index)
    )
    base["_nome"] = nomes_brutos.apply(extrair_nome_pessoa_limpo)
    base["_vago"] = nomes_brutos.apply(lambda s: "VAGO" in normalizar_texto(s))

    # Totais iguais aos da linha TOTAL da tabela (todos os vendedores)
    meta_tot = float(base["_meta"].sum())
    real_tot = float(base["_real"].sum())
    if meta_tot <= 0:
        return []
    pct_tot = real_tot / meta_tot * 100
    gap_tot = max(meta_tot - real_tot, 0.0)

    # Ranking/contagem: só vendedores com meta
    com_meta = base[base["_meta"] > 0].copy()
    com_meta["_pct"] = com_meta["_real"] / com_meta["_meta"] * 100
    com_meta["_gap"] = (com_meta["_meta"] - com_meta["_real"]).clip(lower=0)
    nomeaveis = com_meta[~com_meta["_vago"]]

    t = html.escape(pac.get("titulo", ""))
    linhas = []

    # 1) Situação geral
    if gap_tot > 0:
        linhas.append(
            f"<strong>Resultado:</strong> {fq(real_tot)} realizados de {fq(meta_tot)} de meta "
            f"(<strong>{_fmt_pct_1(pct_tot)}</strong>); faltam <strong>{fq(gap_tot)}</strong>."
        )
    else:
        linhas.append(
            f"<strong>Resultado:</strong> total da equipe acima da meta - {fq(real_tot)} realizados de "
            f"{fq(meta_tot)} (<strong>{_fmt_pct_1(pct_tot)}</strong>)."
        )

    # 2) Ritmo pelos dias úteis (só enquanto a meta não foi batida)
    du_total, du_dec = calcular_ritmo_dias_uteis(data_ref)
    if du_total > 0 and du_dec > 0 and gap_tot > 0:
        pct_tempo = du_dec / du_total * 100
        projecao = real_tot / du_dec * du_total
        if tipo_real != "moeda":
            projecao = float(round(projecao))
        proj_pct = projecao / meta_tot * 100
        du_rest = du_total - du_dec
        situacao = "a meta é batida" if proj_pct >= 100 else "a meta não é batida"
        txt_ritmo = (
            f"<strong>Ritmo:</strong> {du_dec} de {du_total} dias úteis decorridos "
            f"({_fmt_pct_1(pct_tempo)} {_rotulo_periodo(data_ref)}) e {_fmt_pct_1(pct_tot)} da meta realizada. "
            f"No ritmo atual, {situacao}: projeção de <strong>{fq(projecao)} ({_fmt_pct_1(proj_pct)} da meta)</strong>."
        )
        if du_rest > 0:
            nec = gap_tot / du_rest
            nec_txt = (
                formatar_valor_unico(nec, "moeda") if tipo_real == "moeda"
                else f"{_fmt_pct_1(nec)[:-1]} {unidade}".strip()
            )
            txt_ritmo += f" Necessário: {nec_txt} por dia útil nos {du_rest} dias úteis restantes."
            if papel == "GERENTE" and "EQUIPE" in com_meta.columns:
                cm_eq = com_meta.assign(_eq=com_meta["EQUIPE"].fillna("").astype(str).str.strip().replace("", "Sem equipe"))
                txt_ritmo += _quebra_necessario_por_grupo(
                    {"com_meta": cm_eq, "fq": fq, "tipo_real": tipo_real, "unidade": unidade}, "GERENTE", du_dec, du_rest)
        linhas.append(txt_ritmo)

    # 3) Atingimento individual (sempre: o total da equipe pode esconder quem não bateu)
    n_sem_meta = int((base["_meta"] <= 0).sum())
    if not com_meta.empty:
        n_vend = len(com_meta)
        corte = _corte_mecanica_pct(regras) or 100.0
        corte_txt = f"{_fmt_num_curto(corte)}%"
        rot_corte = f" (corte da mecânica: {corte_txt})" if corte != 100.0 else ""
        n_bateu = int((com_meta["_pct"] >= corte).sum())
        n_80 = int(((com_meta["_pct"] >= 80) & (com_meta["_pct"] < corte)).sum())
        n_zero = int((com_meta["_real"] <= 0).sum())
        # Só entram as partes com alguém (nada de "0 de N")
        partes_at = []
        if n_bateu:
            partes_at.append(f"<strong>Atingiram {corte_txt}:</strong> {n_bateu}")
        if n_vend > 1 and n_80:
            partes_at.append(f"<strong>{'Perto da meta' if corte == 100.0 else 'Perto do corte'} (80% ou mais):</strong> {n_80}")
        if n_zero:
            partes_at.append(f"<strong>Sem venda:</strong> {n_zero}")
        # Quem está sem meta não participa: não entra no atingimento (fica só no aviso de conferência da página)
        if partes_at:
            linhas.append(
                f"<strong>Atingimento individual{rot_corte}</strong> — {n_vend} vendedor(es) com meta:<br>"
                + "<br>".join(f"&nbsp;&nbsp;&bull; {p_at}" for p_at in partes_at)
            )

        if gap_tot <= 0 and n_bateu < n_vend:
            abaixo = nomeaveis[nomeaveis["_pct"] < corte].sort_values("_gap", ascending=False)
            nomes_ab = ", ".join(
                f"{html.escape(r['_nome'])} ({_fmt_pct_1(r['_pct'])})" for r in abaixo.head(5).to_dict("records")
            )
            linhas.append(
                f"<strong>Atenção:</strong> a meta da equipe foi superada, mas {n_vend - n_bateu} "
                f"vendedor(es) com meta seguem abaixo de {_fmt_num_curto(corte)}%" + (f": {nomes_ab}." if nomes_ab else ".")
            )

    # 3b) Concentração do resultado em poucas pessoas
    if real_tot > 0 and len(base) > 1:
        top_real = base[~base["_vago"]].nlargest(1, "_real")
        if not top_real.empty:
            share_top = float(top_real["_real"].iloc[0]) / real_tot * 100
            if share_top >= 50:
                linhas.append(
                    f"<strong>Concentração:</strong> {html.escape(top_real['_nome'].iloc[0])} responde por "
                    f"{_fmt_pct_1(share_top)} do realizado da equipe."
                )

    # 4) Destaques por % atingido (com meta mínima) — só faz sentido com mais de 1 vendedor
    if len(com_meta) > 1 and not nomeaveis.empty:
        meta_min = float(com_meta["_meta"].median()) * INSIGHT_FATOR_META_MINIMA
        cand = nomeaveis[(nomeaveis["_meta"] >= meta_min) & (nomeaveis["_real"] > 0)]
        top = cand.sort_values(["_pct", "_real"], ascending=False).head(INSIGHT_TOP_DESTAQUES)
        if not top.empty:
            itens = [
                f"{html.escape(r['_nome'])} ({_fmt_pct_1(r['_pct'])}: {fq(r['_real'])} de {fq(r['_meta'])})"
                for r in top.to_dict("records")
            ]
            linhas.append("<strong>Destaques (% da meta):</strong> " + "; ".join(itens) + ".")

    # 4b) Faixas da mecânica (lidas da arte pela IA, aplicadas aqui em Python)
    linhas.extend(_fatos_faixas_mecanica(com_meta, nomeaveis, regras, t, fq, tipo_real))

    # 5) Concentração do gap
    if gap_tot > 0 and len(com_meta) > 1 and not nomeaveis.empty:
        tg = nomeaveis[nomeaveis["_gap"] > 0].nlargest(INSIGHT_TOP_GAP, "_gap")
        if not tg.empty:
            soma_gaps = float(com_meta["_gap"].sum()) or gap_tot
            share = float(tg["_gap"].sum()) / soma_gaps * 100
            nomes_gap = ", ".join(
                f"{html.escape(r['_nome'])} (faltam {fq(r['_gap'])})" for r in tg.to_dict("records")
            )
            escopo = {"GERENTE": "na gerência", "SUPERVISOR": "na equipe"}.get(papel, "na equipe")
            linhas.append(
                f"<strong>Foco (maiores gaps):</strong> {nomes_gap}. Juntos, representam "
                f"{_fmt_pct_1(share)} de tudo o que falta {escopo} para os vendedores baterem a meta."
            )

    # 6) Zerados com meta (nomes)
    zer = nomeaveis[nomeaveis["_real"] <= 0].sort_values("_meta", ascending=False)
    if not zer.empty:
        nomes_z = ", ".join(html.escape(n) for n in zer["_nome"].head(INSIGHT_MAX_NOMES_ZERADOS))
        extra = f" e mais {len(zer) - INSIGHT_MAX_NOMES_ZERADOS}" if len(zer) > INSIGHT_MAX_NOMES_ZERADOS else ""
        linhas.append(f"<strong>Sem venda:</strong> {nomes_z}{extra}.")

    # 7) Comparativo entre grupos: Trade -> gerências (com compilado por gerência); Gerente -> equipes
    col_grupo = {"TRADE": "GERENCIA", "GERENTE": "EQUIPE"}.get(papel)
    if col_grupo and col_grupo in com_meta.columns:
        cm = com_meta.assign(_g=com_meta[col_grupo].fillna("").astype(str).str.strip())
        cm = cm[cm["_g"] != ""]
        grp = cm.groupby("_g").agg(
            meta=("_meta", "sum"), real=("_real", "sum"), n=("_meta", "size"),
            bateu=("_pct", lambda s_pct: int((s_pct >= 100).sum())),
        )
        grp = grp[grp["meta"] > 0]
        if len(grp) >= 2:
            grp["pct"] = grp["real"] / grp["meta"] * 100
            grp = grp.sort_values("pct", ascending=False)
            rotulo_grp = "Gerências" if papel == "TRADE" else "Equipes"
            linhas.append(
                f"<strong>{rotulo_grp} por % da meta:</strong> "
                + " · ".join(f"{html.escape(str(g))} {_fmt_pct_1(r['pct'])}" for g, r in grp.iterrows())
                + "."
            )
            if papel == "TRADE":
                for g, r in grp.iterrows():
                    sub = cm[(cm["_g"] == g) & (~cm["_vago"])]
                    txt_g = (
                        f"<strong>{html.escape(str(g))}:</strong> {fq(r['real'])} de {fq(r['meta'])} "
                        f"({_fmt_pct_1(r['pct'])}); {int(r['bateu'])} de {int(r['n'])} vendedor(es) bateram 100%"
                    )
                    sub_gap = sub[sub["_gap"] > 0]
                    if not sub_gap.empty:
                        maior = sub_gap.nlargest(1, "_gap").iloc[0]
                        txt_g += f"; maior gap: {html.escape(maior['_nome'])} (faltam {fq(maior['_gap'])})"
                    linhas.append(txt_g + ".")

    return linhas


def _obter_fila_modelos_gemini(api_key, modelo_preferido):
    """
    Retorna uma lista ordenada de modelos Gemini candidatos (priorizando o modelo
    configurado e variantes 3.x / Flash Lite mais recentes).
    """
    cache_key = f"_gemini_modelos_fila_{api_key[:8]}"
    if cache_key in st.session_state:
        return st.session_state[cache_key]

    prioridade_padrao = [
        modelo_preferido,
        "gemini-3.5-flash-lite",
        "gemini-3.5-flash",
        "gemini-3-flash-preview",
        "gemini-2.5-flash-lite",
    ]
    fila = [m for m in dict.fromkeys(prioridade_padrao) if m]

    try:
        url_lista = "https://generativelanguage.googleapis.com/v1beta/models"
        resp = requests.get(url_lista, headers={"x-goog-api-key": api_key}, timeout=12)
        if resp.ok:
            descobertos = []
            for item in resp.json().get("models", []):
                metodos = item.get("supportedGenerationMethods", [])
                nome_curto = item.get("name", "").replace("models/", "")
                if "generateContent" in metodos and "gemini" in nome_curto.lower():
                    if not any(x in nome_curto.lower() for x in ("image", "vision", "embedding", "aqa", "tts", "2.0", "1.5")):
                        descobertos.append(nome_curto)
            for m in sorted(descobertos, reverse=True):
                if m not in fila:
                    fila.append(m)
    except Exception:
        pass

    st.session_state[cache_key] = fila
    return fila


_RE_NUMERO_TEXTO = re.compile(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+(?:,\d+)?")


def _numeros_no_texto(texto):
    numeros = []
    for m in _RE_NUMERO_TEXTO.findall(str(texto)):
        try:
            numeros.append(float(m.replace(".", "").replace(",", ".")))
        except ValueError:
            continue
    return numeros


def _resposta_ia_valida(texto_ia, texto_fatos):
    """Rejeita a resposta se ela citar número que não está nos fatos (tolerância de arredondamento)."""
    if not texto_ia or len(texto_ia.strip()) < 40:
        return False, "resposta vazia ou curta demais"
    permitidos = _numeros_no_texto(texto_fatos)
    for n in _numeros_no_texto(texto_ia):
        ok = any(abs(n - a) <= 0.051 or (abs(n - a) < 1 and n == round(a)) for a in permitidos)
        if not ok:
            return False, f"número {n:g} não consta nos fatos calculados"
    return True, ""


# ==============================================================================
# CACHE DE IA EM DISCO (%APPDATA%) — ECONOMIA DE TOKENS
# - Mecânica: chave = hash das imagens. Arte igual -> reaproveita a leitura.
# - Insight: chave = hash do prompt completo (fatos + regras + tabela).
#   Arquivo sem mudança -> mesmo prompt -> reaproveita. Dados mudaram (mesmo
#   com nomes iguais) -> fatos mudam -> prompt muda -> gera de novo.
# ==============================================================================
ARQUIVO_CACHE_IA = os.path.join(PASTA_APPDATA, "cache_ia_trade.json")
VERSAO_PROMPT_MECANICA = "mec-v1"
VERSAO_PROMPT_INSIGHT = "ins-v5"
DIAS_RETENCAO_CACHE_IA = 45
LIMITE_LINHAS_TABELA_IA = 40


def _hash_texto(*partes):
    return hashlib.sha256("\x1f".join(str(p) for p in partes).encode("utf-8")).hexdigest()


def _carregar_cache_ia():
    try:
        with open(ARQUIVO_CACHE_IA, "r", encoding="utf-8") as f:
            dados = json.load(f)
        if not isinstance(dados, dict):
            raise ValueError
    except Exception:
        dados = {}
    dados.setdefault("mecanicas", {})
    dados.setdefault("insights", {})
    if _importar_pacote_claude(dados):
        _salvar_cache_ia(dados)
    return dados


def _importar_pacote_claude(dados):
    """Pacote de respostas que o Claude preparou fora do portal (respostas_claude\\importar_cache.json):
    entra só o que ainda não existe no cache; depois o arquivo vai para respostas_claude\\usadas."""
    caminho = os.path.join(PASTA_APPDATA, "respostas_claude", "importar_cache.json")
    if not os.path.exists(caminho):
        return False
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            pacote = json.load(f)
        novos = 0
        for secao in ("mecanicas", "insights"):
            for k, v in (pacote.get(secao) or {}).items():
                if k not in dados[secao] and isinstance(v, dict):
                    dados[secao][k] = v
                    novos += 1
        destino = os.path.join(PASTA_APPDATA, "respostas_claude", "usadas")
        os.makedirs(destino, exist_ok=True)
        os.replace(caminho, os.path.join(destino, f"importar_cache_{datetime.now().strftime('%Y%m%d-%H%M%S')}.json"))
        return novos > 0
    except Exception:
        return False


def _salvar_cache_ia(cache):
    try:
        limite = (datetime.now() - timedelta(days=DIAS_RETENCAO_CACHE_IA)).strftime("%Y-%m-%d")
        for secao in ("mecanicas", "insights", "regras_ia", "params_ia"):
            cache[secao] = {
                k: v for k, v in cache.get(secao, {}).items()
                if isinstance(v, dict) and str(v.get("usado_em", v.get("criado_em", ""))) >= limite
            }
        os.makedirs(PASTA_APPDATA, exist_ok=True)
        tmp = ARQUIVO_CACHE_IA + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False, indent=1)
        os.replace(tmp, ARQUIVO_CACHE_IA)
    except Exception:
        pass


def _forca_modelo_gemini(nome):
    n = nome.lower()
    if "pro" in n:
        base = 0
    elif "lite" in n:
        base = 2
    elif "flash" in n:
        base = 1
    else:
        base = 3
    return (base, "preview" in n or "exp" in n)


def _chamar_gemini_com_fila(prompt, api_key, modelo, partes_extras=None, json_saida=False, max_tokens=2048,
                            preferir_forte=False):
    fila = list(_obter_fila_modelos_gemini(api_key, modelo))
    chave_ok = f"_gemini_modelo_ok_{api_key[:8]}" + ("_forte" if preferir_forte else "")
    if preferir_forte:
        fila = sorted(fila, key=_forca_modelo_gemini)
    modelo_ok = st.session_state.get(chave_ok)
    if modelo_ok:
        fila = [modelo_ok] + [m for m in fila if m != modelo_ok]

    config_geracao = {"temperature": 0.2, "maxOutputTokens": max_tokens}
    if json_saida:
        config_geracao["responseMimeType"] = "application/json"

    ultimo_erro = None
    for mod_atual in fila:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{mod_atual}:generateContent"
        try:
            resp = requests.post(
                url,
                headers={"Content-Type": "application/json", "x-goog-api-key": api_key},
                json={
                    "contents": [{"parts": [{"text": prompt}] + list(partes_extras or [])}],
                    "generationConfig": config_geracao,
                },
                timeout=40 if partes_extras else (90 if max_tokens > 2048 else 25),
            )
        except requests.RequestException as e_req:
            ultimo_erro = f"{mod_atual}: falha de conexão ({e_req})"
            continue

        if resp.status_code in (404, 429, 500, 503):
            ultimo_erro = f"{mod_atual}: HTTP {resp.status_code}"
            continue
        if not resp.ok:
            raise RuntimeError(f"Gemini ({mod_atual}) HTTP {resp.status_code}: {resp.text[:250]}")

        data = resp.json()
        cands = data.get("candidates") or []
        if not cands:
            motivo = (data.get("promptFeedback") or {}).get("blockReason", "sem candidatos")
            raise RuntimeError(f"Gemini ({mod_atual}) não retornou texto: {motivo}")

        cand = cands[0]
        parts = (cand.get("content") or {}).get("parts") or []
        texto = "".join(p.get("text", "") for p in parts if not p.get("thought")).strip()
        fim = cand.get("finishReason", "")
        if fim == "MAX_TOKENS":
            raise RuntimeError(f"Gemini ({mod_atual}) resposta truncada (MAX_TOKENS).")
        if not texto:
            raise RuntimeError(f"Gemini ({mod_atual}) resposta vazia (finishReason={fim}).")

        st.session_state[chave_ok] = mod_atual
        um = data.get("usageMetadata") or {}
        st.session_state["_gemini_ultimo_uso"] = {
            "modelo": mod_atual,
            "entrada": um.get("promptTokenCount"),
            "saida": (um.get("candidatesTokenCount") or 0) + (um.get("thoughtsTokenCount") or 0) if um else None,
            "total": um.get("totalTokenCount"),
        }
        return texto

    raise RuntimeError(ultimo_erro or "Nenhum modelo Gemini respondeu.")


# ==============================================================================
# LEITURA DA MECÂNICA (ARTE DA CAMPANHA) PELA IA — UMA VEZ POR ARTE
# ==============================================================================
PROMPT_LEITURA_MECANICA = """Você está lendo a arte/regulamento de uma campanha comercial de incentivo para vendedores de uma distribuidora.
Extraia as regras e responda APENAS com um JSON válido, sem nenhum texto fora dele, exatamente neste formato:
{
  "resumo": "como a campanha funciona, em até 350 caracteres",
  "metrica_principal": "o que é medido (ex.: unidades vendidas dos SKUs X e Y)",
  "base_faixas": "percentual_meta" | "quantidade" | "nenhuma",
  "faixas": [{"minimo": 80, "premio": 50.0, "descricao": "texto curto da faixa"}],
  "unidade_premio": "R$" | "pontos" | "outro",
  "premio_por": "vendedor" | "equipe" | "desconhecido",
  "criterios": ["condições obrigatórias para ganhar, ex.: mix mínimo, positivação"],
  "periodo": "período da campanha como escrito na arte",
  "confianca": "alta" | "media" | "baixa"
}
Regras:
- Use SOMENTE o que está escrito na imagem. Não invente valores.
- Se algo não estiver claro, use null ou lista vazia e marque "confianca": "baixa".
- "percentual_meta": faixas por % da meta (80 = 80%). "quantidade": faixas por unidades/caixas vendidas. "nenhuma": sem faixas.
- Valores monetários como número (R$ 50,00 -> 50.0). Ordene as faixas do menor para o maior mínimo."""


def _preparar_imagens_para_ia(imagens_bytes, max_lado=1600, max_imagens=4):
    partes = []
    for img_b in (imagens_bytes or [])[:max_imagens]:
        try:
            img = Image.open(io.BytesIO(img_b))
            if img.mode not in ("RGB", "L"):
                img = img.convert("RGB")
            img.thumbnail((max_lado, max_lado))
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=85)
            partes.append({
                "inline_data": {
                    "mime_type": "image/jpeg",
                    "data": base64.b64encode(buf.getvalue()).decode("ascii"),
                }
            })
        except Exception:
            continue
    return partes


def _parse_json_ia(texto):
    t = str(texto or "").strip()
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", t, flags=re.IGNORECASE).strip()
    ini, fim = t.find("{"), t.rfind("}")
    if ini < 0 or fim <= ini:
        raise ValueError("a IA não devolveu JSON")
    return json.loads(t[ini:fim + 1])


def _normalizar_regras_mecanica(bruto):
    if not isinstance(bruto, dict):
        raise ValueError("JSON da mecânica em formato inesperado")

    def num(v):
        if v is None or isinstance(v, bool):
            return None
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).replace("R$", "").replace("%", "").strip()
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return None

    base = str(bruto.get("base_faixas") or "nenhuma").strip().lower()
    if base not in ("percentual_meta", "quantidade", "nenhuma"):
        base = "nenhuma"

    faixas = []
    for f in bruto.get("faixas") or []:
        if not isinstance(f, dict):
            continue
        minimo = num(f.get("minimo"))
        if minimo is None:
            continue
        faixas.append({
            "minimo": minimo,
            "premio": num(f.get("premio")),
            "descricao": str(f.get("descricao") or "")[:120],
        })
    faixas.sort(key=lambda x: x["minimo"])
    if base == "percentual_meta" and faixas and max(f["minimo"] for f in faixas) <= 1.5:
        for f in faixas:
            f["minimo"] = f["minimo"] * 100.0

    conf = str(bruto.get("confianca") or "baixa").strip().lower()
    if conf not in ("alta", "media", "baixa"):
        conf = "baixa"
    premio_por = str(bruto.get("premio_por") or "desconhecido").strip().lower()
    if premio_por not in ("vendedor", "equipe", "desconhecido"):
        premio_por = "desconhecido"

    return {
        "resumo": str(bruto.get("resumo") or "")[:400],
        "metrica_principal": str(bruto.get("metrica_principal") or "")[:200],
        "base_faixas": base,
        "faixas": faixas,
        "unidade_premio": str(bruto.get("unidade_premio") or "R$")[:20],
        "premio_por": premio_por,
        "criterios": [str(c)[:150] for c in (bruto.get("criterios") or []) if str(c).strip()][:6],
        "periodo": str(bruto.get("periodo") or "")[:80],
        "confianca": conf,
    }


def obter_regras_mecanica(imagens_bytes, forcar=False, permitir_chamada=True):
    """Regras da mecânica em cache (por hash da arte). Só chama a IA se a arte for nova ou se forcar=True."""
    if not imagens_bytes:
        return None
    chave = _hash_texto(VERSAO_PROMPT_MECANICA, *[hashlib.sha256(b).hexdigest() for b in imagens_bytes])
    cache = _carregar_cache_ia()
    hoje = datetime.now().strftime("%Y-%m-%d")

    item = cache["mecanicas"].get(chave)
    if item and not forcar:
        if item.get("usado_em") != hoje:
            item["usado_em"] = hoje
            _salvar_cache_ia(cache)
        return item.get("regras")
    if not permitir_chamada:
        return None

    provedor, api_key, modelo = obter_credencial_ia_ativa()
    if provedor != "gemini" or not api_key:
        return None

    flag_falha = f"_mec_falhou_{chave[:16]}"
    if st.session_state.get(flag_falha) and not forcar:
        return None

    partes = _preparar_imagens_para_ia(imagens_bytes)
    if not partes:
        return None

    arq_claude = None
    try:
        texto, arq_claude = _resposta_claude_pronta(chave)
        if texto is None and modo_preparar_claude():
            try:
                _guardar_prompt_para_claude(chave, "mecanica", PROMPT_LEITURA_MECANICA, {}, imagens=imagens_bytes)
            except PreparadoParaClaude:
                st.session_state["_mec_ultimo_erro"] = "preparado para o Claude (arte salva em prompts_ia)"
                return None
        if texto is None:
            texto = _chamar_gemini_com_fila(
                PROMPT_LEITURA_MECANICA, api_key, modelo,
                partes_extras=partes, json_saida=True, max_tokens=4096,
            )
        regras = _normalizar_regras_mecanica(_parse_json_ia(texto))
        _finalizar_resposta_claude(arq_claude)
    except Exception as e_mec:
        if arq_claude:
            _finalizar_resposta_claude(arq_claude, f"leitura inválida: {e_mec}")
            return None
        st.session_state[flag_falha] = True
        st.session_state["_mec_ultimo_erro"] = str(e_mec)
        return None

    cache = _carregar_cache_ia()
    cache["mecanicas"][chave] = {"regras": regras, "criado_em": hoje, "usado_em": hoje}
    _salvar_cache_ia(cache)
    st.session_state.pop(flag_falha, None)
    return regras


def renderizar_regras_mecanica_ia(imagens_bytes, chave):
    provedor, api_key, _ = obter_credencial_ia_ativa()
    if provedor != "gemini" or not api_key or not imagens_bytes:
        return

    regras = obter_regras_mecanica(imagens_bytes, permitir_chamada=False)
    with st.container(border=True):
        c_tit, c_btn = st.columns([3.2, 1.3], vertical_alignment="center")
        with c_tit:
            st.markdown("**Regras da mecânica lidas pela IA** (usadas nos insights de Gerentes/Supervisores)")
        with c_btn:
            rotulo = "🔄 Reler com IA" if regras else "🔍 Ler regras com IA"
            if st.button(rotulo, key=chave, use_container_width=True):
                with st.spinner("Lendo a arte da campanha..."):
                    regras = obter_regras_mecanica(imagens_bytes, forcar=True)
                if not regras:
                    st.error(f"Não foi possível ler a mecânica: {st.session_state.get('_mec_ultimo_erro', 'erro desconhecido')}")

        if not regras:
            st.caption(
                "Ainda não lida. A leitura acontece no primeiro disparo de e-mail com IA "
                "ou ao clicar no botão; depois fica guardada até a arte mudar."
            )
            return

        if regras.get("resumo"):
            st.write(regras["resumo"])
        if regras.get("faixas"):
            base = regras.get("base_faixas")
            df_fx = pd.DataFrame([
                {
                    "Mínimo": (f"{_fmt_num_curto(f['minimo'])}% da meta" if base == "percentual_meta"
                               else _fmt_num_curto(f["minimo"])),
                    "Prêmio": ("" if f.get("premio") is None
                               else (formatar_valor_unico(f["premio"], "moeda") if regras.get("unidade_premio") == "R$"
                                     else f"{_fmt_num_curto(f['premio'])} {regras.get('unidade_premio')}")),
                    "Descrição": f.get("descricao", ""),
                }
                for f in regras["faixas"]
            ])
            st.dataframe(df_fx, hide_index=True, use_container_width=True)
        detalhes = [f"Confiança da leitura: **{regras.get('confianca')}**", f"Prêmio por: {regras.get('premio_por')}"]
        if regras.get("periodo"):
            detalhes.append(f"Período: {regras['periodo']}")
        st.caption(" · ".join(detalhes))
        if regras.get("criterios"):
            st.caption("Critérios: " + " | ".join(regras["criterios"]))
        if regras.get("confianca") == "baixa":
            st.warning("Leitura com confiança baixa: as faixas NÃO serão usadas nos insights. Confira a arte ou clique em Reler.")


# ==============================================================================
# INSIGHT DA IA PARA GERENTE/SUPERVISOR (COM CACHE POR CONTEÚDO)
# ==============================================================================
def _tabela_vendedores_para_ia(pac, limite=LIMITE_LINHAS_TABELA_IA):
    df_v = pac.get("df_bruto_vendedores")
    if df_v is None or df_v.empty:
        return ""
    cols_num = [c for c in pac.get("cols_num", []) if c in df_v.columns]
    cols = [c for c in ["VENDEDOR", "EQUIPE"] if c in df_v.columns] + cols_num
    if not cols:
        return ""
    d = df_v[cols].copy()
    if "VENDEDOR" in d.columns:
        d["VENDEDOR"] = d["VENDEDOR"].apply(extrair_nome_pessoa_limpo)
    d = formatar_valores_df(d, cols_num, df_v)
    return d.head(limite).to_csv(index=False, sep=";")


def _texto_regras_para_prompt(titulo, regras):
    if not regras:
        return ""
    partes = [f"[{titulo}]"]
    if regras.get("resumo"):
        partes.append(f"Como funciona: {regras['resumo']}")
    if regras.get("metrica_principal"):
        partes.append(f"Métrica: {regras['metrica_principal']}")
    if regras.get("criterios"):
        partes.append("Critérios: " + "; ".join(regras["criterios"]))
    if regras.get("faixas") and regras.get("confianca") != "baixa":
        base = regras.get("base_faixas")
        fx = []
        for f in regras["faixas"]:
            lim = f"{_fmt_num_curto(f['minimo'])}% da meta" if base == "percentual_meta" else _fmt_num_curto(f["minimo"])
            pr = ""
            if f.get("premio") is not None:
                pr = (" -> " + formatar_valor_unico(f["premio"], "moeda")) if regras.get("unidade_premio") == "R$" \
                    else f" -> {_fmt_num_curto(f['premio'])} {regras.get('unidade_premio')}"
            fx.append(lim + pr)
        partes.append("Faixas: " + " | ".join(fx))
    partes.append(f"Confiança da leitura: {regras.get('confianca')}")
    return "\n".join(partes)


def _limpar_html_texto(txt):
    t = re.sub(r"<br\s*/?>", " ", str(txt))
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", t))).strip()


def _insights_para_texto(insights):
    """Converte a lista (textos gerais + seções por campanha) em texto agrupado para o prompt."""
    gerais, blocos = [], []
    for item in insights or []:
        if isinstance(item, dict):
            itens = "\n".join(
                (f"  ({_limpar_html_texto(str(i)[len(MARCADOR_SUBTITULO):])})" if str(i).startswith(MARCADOR_SUBTITULO)
                 else f"- {_limpar_html_texto(i)}")
                for i in item.get("itens", []) if str(i).strip()
            )
            if itens:
                blocos.append(f"[{item.get('titulo', '')}]\n{itens}")
        elif str(item).strip():
            gerais.append(f"- {_limpar_html_texto(item)}")
    partes = (["[Geral]\n" + "\n".join(gerais)] if gerais else []) + blocos
    return "\n\n".join(partes)


def _parse_resposta_ia_em_secoes(texto, pacotes, insights_padrao):
    """Lê a resposta da IA ('### Campanha' + '- tópicos') e devolve no mesmo formato do insight padrão."""
    mapa = {normalizar_texto(p.get("titulo", "")): (p.get("titulo", ""), p.get("cor_fundo")) for p in pacotes}

    def formatar(l):
        return re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", html.escape(l))

    gerais, secoes, atual = [], [], None
    for linha in str(texto).splitlines():
        l = linha.strip()
        if not l:
            continue
        if l.startswith("#"):
            nome = l.lstrip("#").strip().strip("*").strip()
            chave = normalizar_texto(nome)
            if chave in ("GERAL", "PANORAMA", "PANORAMA GERAL", "RESUMO"):
                atual = None
                continue
            if "PRIORIDADE" in chave:
                titulo, cor = nome, "#0f172a"
            elif chave in mapa:
                titulo, cor = mapa[chave]
            else:
                melhor, score = None, 0.0
                for k, v in mapa.items():
                    sc = difflib.SequenceMatcher(None, chave, k).ratio()
                    if sc > score:
                        melhor, score = v, sc
                titulo, cor = melhor if (melhor and score >= 0.80) else (nome, None)
            atual = {"titulo": titulo, "cor": cor or "#64748b", "itens": []}
            secoes.append(atual)
            continue
        item = formatar(re.sub(r"^\d{1,2}[.)]\s+", "", l.lstrip("-•* ").strip()))
        if item:
            (atual["itens"] if atual is not None else gerais).append(item)

    secoes = [sec for sec in secoes if sec["itens"]]
    if not secoes and not gerais:
        return []
    linha_elegivel = [i for i in (insights_padrao or []) if isinstance(i, str)][:1]
    return linha_elegivel + gerais + secoes


# =====================================================================================
# MODO "SÓ PREPARAR PARA O CLAUDE" (escondido: só aparece abrindo o portal neste computador)
# Com ele ligado, o botão ✨ monta o prompt de sempre e salva em %APPDATA%\PortalCampanhasTrade\prompts_ia\
# sem chamar a IA. O Claude responde em respostas_claude\<código>.txt; no próximo clique o portal valida
# a resposta com as mesmas regras de sempre e guarda no cache (sem gasto de tokens).
# =====================================================================================
# IA nos insights da página e dos e-mails: desligada (decisão de 15/12/2026). A IA fica só na ⚙️ (leitura da
# mecânica, sugestão de regra/parâmetros). Mudar para True traz de volta o botão ✨ e o "Usar IA" do e-mail.
IA_NOS_INSIGHTS = False
PASTA_PROMPTS_CLAUDE = os.path.join(PASTA_APPDATA, "prompts_ia")
PASTA_RESPOSTAS_CLAUDE = os.path.join(PASTA_APPDATA, "respostas_claude")
USO_CLAUDE = {"modelo": "Claude (gerado no chat, sem gasto do Gemini)", "total": 0}
MSG_PREPARADO_CLAUDE = ("preparado para o Claude: o prompt foi salvo em prompts_ia, sem chamar a IA. "
                        "Depois que o Claude responder, clique de novo para aplicar.")


class PreparadoParaClaude(Exception):
    pass


def _acesso_local():
    """True só quando o portal é aberto neste computador (localhost). Quem entra pelo IP não vê."""
    try:
        ip = getattr(st.context, "ip_address", None)
        if ip and str(ip) not in ("127.0.0.1", "::1"):
            return False
        host = str((st.context.headers or {}).get("Host", "") or "").lower()
        return host.startswith(("localhost", "127.0.0.1", "[::1]"))
    except Exception:
        return False


def modo_preparar_claude():
    return bool(st.session_state.get("modo_preparar_claude")) and _acesso_local()


def _resposta_claude_pronta(chave):
    """(texto, caminho) da resposta que o Claude deixou para este prompt; (None, None) se não houver."""
    caminho = os.path.join(PASTA_RESPOSTAS_CLAUDE, f"{chave[:16]}.txt")
    if not os.path.exists(caminho):
        return None, None
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            return f.read(), caminho
    except Exception:
        return None, None


def _finalizar_resposta_claude(caminho, motivo=""):
    """Aceita: move para respostas_claude\\usadas. Recusada: deixa no lugar e grava o motivo ao lado."""
    if not caminho:
        return
    try:
        if motivo:
            with open(caminho[:-4] + ".motivo.txt", "w", encoding="utf-8") as f:
                f.write(motivo)
            return
        destino = os.path.join(PASTA_RESPOSTAS_CLAUDE, "usadas")
        os.makedirs(destino, exist_ok=True)
        os.replace(caminho, os.path.join(destino, os.path.basename(caminho)))
        p_mot = caminho[:-4] + ".motivo.txt"
        if os.path.exists(p_mot):
            os.remove(p_mot)
        p_pr = os.path.join(PASTA_PROMPTS_CLAUDE, f"{os.path.basename(caminho)[:-4]}.json")
        for nome in os.listdir(PASTA_PROMPTS_CLAUDE) if os.path.isdir(PASTA_PROMPTS_CLAUDE) else []:
            if nome.endswith(os.path.basename(caminho)[:-4] + ".json"):
                os.makedirs(os.path.join(PASTA_PROMPTS_CLAUDE, "aplicados"), exist_ok=True)
                os.replace(os.path.join(PASTA_PROMPTS_CLAUDE, nome), os.path.join(PASTA_PROMPTS_CLAUDE, "aplicados", nome))
    except Exception:
        pass


def _guardar_prompt_para_claude(chave, tipo, prompt, meta=None, imagens=None):
    """Salva o prompt (e as imagens da arte, se houver) para o Claude e interrompe a chamada."""
    os.makedirs(PASTA_PROMPTS_CLAUDE, exist_ok=True)
    cod = chave[:16]
    reg = dict(meta or {}, chave=chave, codigo=cod, tipo=tipo, criado_em=datetime.now().strftime("%Y-%m-%d %H:%M"),
               resposta_em=os.path.join(PASTA_RESPOSTAS_CLAUDE, f"{cod}.txt"), prompt=prompt)
    if imagens:
        nomes = []
        for i, b in enumerate(imagens):
            nome = f"{tipo}_{cod}_{i + 1}.png"
            try:
                with open(os.path.join(PASTA_PROMPTS_CLAUDE, nome), "wb") as f:
                    f.write(b)
                nomes.append(nome)
            except Exception:
                pass
        reg["imagens"] = nomes
    with open(os.path.join(PASTA_PROMPTS_CLAUDE, f"{tipo}_{cod}.json"), "w", encoding="utf-8") as f:
        json.dump(reg, f, ensure_ascii=False, indent=1)
    raise PreparadoParaClaude()


def _contar_pendentes_claude():
    if not os.path.isdir(PASTA_PROMPTS_CLAUDE):
        return 0, 0
    prompts = [n for n in os.listdir(PASTA_PROMPTS_CLAUDE) if n.endswith(".json")]
    prontas = [n for n in prompts if os.path.exists(os.path.join(PASTA_RESPOSTAS_CLAUDE, n.rsplit("_", 1)[-1][:-5] + ".txt"))]
    return len(prompts), len(prontas)


def renderizar_opcao_claude():
    """Expander escondido no fim do Calendário geral da ⚙️ (só neste computador)."""
    if not _acesso_local():
        return
    with st.expander("🔧 Avançado", expanded=bool(st.session_state.get("modo_preparar_claude"))):
        st.toggle("Só preparar para o Claude (sem chamar a IA)", key="_tg_preparar_claude",
                  value=bool(st.session_state.get("modo_preparar_claude")),
                  on_change=lambda: st.session_state.update(
                      modo_preparar_claude=bool(st.session_state.get("_tg_preparar_claude"))),
                  help="Ligado: o botão ✨ Insight com IA salva o prompt para o Claude e não gasta tokens. "
                       "Vale só nesta aba do navegador e só neste computador.")
        n_pr, n_ok = _contar_pendentes_claude()
        st.caption(f"Prompts aguardando o Claude: {n_pr} · com resposta pronta para aplicar: {n_ok}. "
                   f"Pasta: {PASTA_PROMPTS_CLAUDE}")


# ---------- Avaliações (👍/👎) usadas para aprimorar os próximos insights ----------
MAX_AVALIACOES_PROMPT = 5


def _ler_avaliacoes_ia():
    regs = []
    try:
        with open(ARQUIVO_FEEDBACK_IA, "r", encoding="utf-8") as f:
            for linha in f:
                try:
                    regs.append(json.loads(linha))
                except Exception:
                    continue
    except Exception:
        pass
    return regs


def _texto_avaliacoes_ia(papel, titulos_campanhas):
    """Comentários de 👎 do time para esta visão (primeiro os da mesma campanha). Vazio quando não há,
    para não mudar o prompt (nem o cache) de quem ainda não avaliou."""
    alvo = set(titulos_campanhas or [])
    regs = [r for r in _ler_avaliacoes_ia()
            if r.get("voto") == "👎" and str(r.get("comentario") or "").strip() and r.get("visao") == papel]
    if not regs:
        return ""
    regs.sort(key=lambda r: (r.get("campanha") in alvo, r.get("em", "")), reverse=True)
    vistos, linhas = set(), []
    for r in regs:
        c = re.sub(r"\s+", " ", str(r["comentario"]).strip())[:200]
        if normalizar_texto(c) in vistos:
            continue
        vistos.add(normalizar_texto(c))
        linhas.append(f"- {c}")
        if len(linhas) >= MAX_AVALIACOES_PROMPT:
            break
    return ("AVALIAÇÕES DO TIME SOBRE INSIGHTS ANTERIORES (o que faltou ou sobrou; ajuste o texto a elas, "
            "sem mudar as regras abaixo e sem copiar números daqui):\n" + "\n".join(linhas) + "\n\n")


def _registrar_status_ia(origem, detalhe):
    st.session_state["_ia_status_ultimo"] = {"origem": origem, "detalhe": detalhe}


def aprimorar_insights_com_ia_arquivo_gerado(
    papel,
    nome_pessoa,
    pacotes_arquivo_gerado,
    insights_padronizados,
    config_insights=None,
    modelo="parcial",
    nivel_ia="baixo",
):
    """
    Acionado SOMENTE para GERENTE/SUPERVISOR com token configurado.
    A IA recebe: fatos calculados em Python (só vendedores), regras da mecânica
    lidas da arte e a tabela de vendedores como apoio. Ela só redige.
    Resposta com número fora desse material é descartada.
    Cache: mesmo prompt (mesmos dados) -> reaproveita a resposta sem chamar a API.
    """
    if papel not in ("GERENTE", "SUPERVISOR", "TRADE"):
        return insights_padronizados

    provedor, api_key, modelo_llm = obter_credencial_ia_ativa()
    if not provedor or not api_key:
        _registrar_status_ia("padrao", "IA desativada (nenhuma chave encontrada nas variáveis de ambiente).")
        return insights_padronizados

    texto_fatos = _insights_para_texto(insights_padronizados)
    if not texto_fatos.strip():
        return insights_padronizados

    st.session_state["_ia_uso_ultimo"] = None
    if nivel_ia in ("medio", "alto"):
        return _aprimorar_insights_nivel(papel, pacotes_arquivo_gerado, insights_padronizados, config_insights,
                                         modelo, nivel_ia, provedor, api_key, modelo_llm)

    cfg_ins = config_insights or {}
    foco_analise = cfg_ins.get("modo", MODOS_INSIGHT[0])
    if cfg_ins.get("col_a"):
        foco_analise += f" | Coluna principal: {cfg_ins['col_a']}"
    if cfg_ins.get("col_b"):
        foco_analise += f" vs {cfg_ins['col_b']}"

    if papel == "TRADE":
        cargo_desc = "Time de Trade Marketing (visão consolidada da empresa, compara as gerências)"
        instrucao_leitor = 'Escreva em terceira pessoa ("a empresa", "as gerências"), em tom de relatório executivo.'
    elif papel == "GERENTE":
        cargo_desc = "Gerente Regional de Vendas (compara equipes e cobra os supervisores)"
        instrucao_leitor = 'Escreva para ele em segunda pessoa ("sua regional"), sem citar o nome dele.'
    else:
        cargo_desc = "Supervisor de Equipe (cobra os vendedores individualmente)"
        instrucao_leitor = 'Escreva para ele em segunda pessoa ("sua equipe"), sem citar o nome dele.'

    titulos = " | ".join(p.get("titulo", "") for p in pacotes_arquivo_gerado)
    texto_regras = "\n\n".join(
        t for t in (_texto_regras_para_prompt(p.get("titulo", ""), p.get("regras_mecanica")) for p in pacotes_arquivo_gerado) if t
    ) or "(mecânica não disponível)"
    texto_tabelas = "\n\n".join(
        f"=== {p.get('titulo', '')} ===\n{tab}"
        for p in pacotes_arquivo_gerado
        for tab in [_tabela_vendedores_para_ia(p)]
        if tab
    ) or "(sem tabela)"

    texto_contexto = _texto_contexto_ia(pacotes_arquivo_gerado, papel, config_insights, modelo)
    prompt = f"""Você redige o bloco "Destaques e Insights" de um e-mail de acompanhamento de campanhas comerciais da distribuidora Distribuidora.
Leitor: {cargo_desc}. {instrucao_leitor}
Foco solicitado pelo usuário: {foco_analise}.
Modelo do e-mail: {MODELOS_INSIGHT_EMAIL.get(modelo, MODELOS_INSIGHT_EMAIL["parcial"])}. {TOM_IA_MODELO.get(modelo, TOM_IA_MODELO["parcial"])}
Campanhas: {titulos}

CONTEXTO DE CADA CAMPANHA (calculado pelo sistema; os números daqui também podem ser usados):
{texto_contexto}

REGRAS DE NEGÓCIO:
{_regras_negocio_ia(modelo, len(pacotes_arquivo_gerado))}

{_texto_avaliacoes_ia(papel, [p.get("titulo", "") for p in pacotes_arquivo_gerado])}REGRAS ESTRITAS:
1. Os números do texto devem vir dos FATOS VERIFICADOS, do CONTEXTO ou das REGRAS DA MECÂNICA. Não faça contas, não some, não ranqueie e não crie comparações novas. Copie os números exatamente como aparecem.
2. Use a mecânica para explicar o que importa (ex.: quem está perto de subir de faixa, critério que pode tirar alguém do prêmio). Se a confiança da leitura for "baixa", não cite faixas nem prêmios da mecânica.
3. A tabela de vendedores é só contexto. Não calcule nada a partir dela.
4. Nunca compare gerente ou supervisor com vendedores e nunca trate a meta consolidada do gestor como meta individual.
5. Não use nomes de colunas de planilha; escreva "meta", "realizado", "unidades". Não mencione premiação igual a R$ 0,00. Não cite datas.
6. Organize por campanha, nesta estrutura exata (sem nenhum texto fora dela):
### <nome exato da campanha, igual à lista de Campanhas>
- 2 a 4 tópicos curtos dessa campanha (comece pela Meta Distribuidora quando ela estiver pendente; senão, pelo ritmo/projeção)
(repita uma seção ### por campanha, na mesma ordem da lista; nunca misture campanhas na mesma seção)
### Prioridade da semana
- 1 a 2 tópicos com a ação prioritária (em quem focar)
7. Sem saudação, despedida ou emojis. Use **negrito** só para números-chave e nomes de foco.

FATOS VERIFICADOS (calculados somente com vendedores, agrupados por campanha):
{texto_fatos}

REGRAS DA MECÂNICA (lidas da arte de cada campanha):
{texto_regras}

TABELA DE VENDEDORES (apenas contexto, sem gerente/supervisor):
{texto_tabelas}
"""

    # O arquivo .py tem quebras de linha do Windows (CRLF); no Windows elas entram no texto do prompt.
    # Normaliza para "\n" para a chave do cache ser a mesma em qualquer computador.
    prompt = prompt.replace("\r\n", "\n")
    chave_cache = _hash_texto(VERSAO_PROMPT_INSIGHT, provedor, modelo_llm, prompt)
    hoje = datetime.now().strftime("%Y-%m-%d")
    cache = _carregar_cache_ia()
    item = cache["insights"].get(chave_cache)
    if item:
        if item.get("usado_em") != hoje:
            item["usado_em"] = hoje
            _salvar_cache_ia(cache)
        if item.get("status") == "ok" and item.get("linhas"):
            uso_txt = _descrever_uso(item.get("uso"))
            st.session_state["_ia_uso_ultimo"] = item.get("uso")
            _registrar_status_ia("cache", f"nível Baixo: reaproveitado (dados sem mudança desde {item.get('criado_em', '?')}), sem gasto de tokens"
                                 + (f". Na geração: {uso_txt}." if uso_txt else "."))
            return item["linhas"]
        _registrar_status_ia("padrao", f"insight padronizado (a IA já havia sido descartada para estes mesmos dados: {item.get('motivo', '')}).")
        return insights_padronizados

    def _guardar(status, linhas=None, motivo="", uso=None):
        c = _carregar_cache_ia()
        c["insights"][chave_cache] = {
            "status": status, "linhas": linhas or [], "motivo": motivo,
            "criado_em": hoje, "usado_em": hoje, "uso": uso or {}, "nivel": "baixo",
        }
        _salvar_cache_ia(c)

    try:
        texto_resposta = ""
        uso = None
        texto_cl, arq_claude = _resposta_claude_pronta(chave_cache)

        if texto_cl is not None:
            texto_resposta, uso = texto_cl, dict(USO_CLAUDE)
            st.session_state["_ia_uso_ultimo"] = uso
        elif modo_preparar_claude():
            _guardar_prompt_para_claude(chave_cache, "ins-baixo", prompt,
                                        {"nivel": "baixo", "visao": papel, "modelo_insight": modelo, "campanhas": titulos})
        elif provedor == "gemini":
            texto_resposta, uso = _chamar_llm(provedor, api_key, modelo_llm, prompt)
            st.session_state["_ia_uso_ultimo"] = uso

        elif provedor == "openai":
            resp = requests.post(
                "https://api.openai.com/v1/chat/completions",
                headers={
                    "Authorization": f"Bearer {api_key}",
                    "Content-Type": "application/json",
                },
                json={
                    "model": modelo_llm,
                    "messages": [{"role": "user", "content": prompt}],
                    "temperature": 0.2,
                    "max_tokens": 1024,
                },
                timeout=25,
            )
            if not resp.ok:
                raise RuntimeError(f"OpenAI HTTP {resp.status_code}: {resp.text[:250]}")
            choices = resp.json().get("choices", [])
            if choices:
                texto_resposta = (choices[0].get("message", {}).get("content") or "").strip()

        elif provedor == "claude":
            resp = requests.post(
                "https://api.anthropic.com/v1/messages",
                headers={
                    "x-api-key": api_key,
                    "anthropic-version": "2023-06-01",
                    "Content-Type": "application/json",
                },
                json={
                    "model": modelo_llm,
                    "max_tokens": 1024,
                    "temperature": 0.2,
                    "messages": [{"role": "user", "content": prompt}],
                },
                timeout=25,
            )
            if not resp.ok:
                raise RuntimeError(f"Claude HTTP {resp.status_code}: {resp.text[:250]}")
            content = resp.json().get("content", [])
            texto_resposta = "".join(
                blk.get("text", "") for blk in content if blk.get("type") == "text"
            ).strip()

        texto_validacao = "\n".join([texto_fatos, texto_contexto, titulos, texto_regras, texto_tabelas])
        valido, motivo = _resposta_ia_valida(texto_resposta, texto_validacao)
        if not valido:
            if arq_claude:
                _finalizar_resposta_claude(arq_claude, motivo)
                _registrar_status_ia("padrao", f"nível Baixo: resposta do Claude recusada ({motivo}); arquivo mantido para corrigir.")
                return insights_padronizados
            _guardar("rejeitado", motivo=motivo, uso=uso)
            _registrar_status_ia("padrao", f"nível Baixo: resposta da IA descartada ({motivo}); usando o insight padronizado.")
            return insights_padronizados

        linhas_ia = _parse_resposta_ia_em_secoes(texto_resposta, pacotes_arquivo_gerado, insights_padronizados)

        if not linhas_ia:
            _registrar_status_ia("padrao", "a IA respondeu vazio; usando o insight padronizado.")
            return insights_padronizados

        _guardar("ok", linhas=linhas_ia, uso=uso)
        _finalizar_resposta_claude(arq_claude)
        _registrar_status_ia("nova", f"nível Baixo: gerado agora ({_descrever_uso(uso) or provedor + ' · ' + modelo_llm}) e guardado para reaproveitar.")
        return linhas_ia

    except PreparadoParaClaude:
        _registrar_status_ia("padrao", f"nível Baixo: {MSG_PREPARADO_CLAUDE}")
        return insights_padronizados
    except Exception as e_ia:
        # Erro de API não vai para o cache: tenta de novo na próxima vez
        _registrar_status_ia("padrao", f"erro na API ({provedor}): {e_ia}. Usando o insight padronizado.")
        return insights_padronizados


# ==============================================================================
# NÍVEIS DE IA (BAIXO / MÉDIO / ALTO)
# - Baixo: prompt original (redige os destaques calculados).
# - Médio: + fatos extras calculados em Python + 3 prioridades da semana (com exemplos de estilo).
# - Alto: + mecânica + tabela completa; a IA escolhe/combina fatos por código (F1, F2...)
#         e o Python monta o texto com os números. Prefere o modelo mais forte da fila.
# Cada nível tem cache próprio (a chave inclui a versão do prompt do nível).
# ==============================================================================
NIVEIS_IA = {
    "baixo": "Baixo (≈1x tokens)",
    "medio": "Médio (≈2-3x tokens)",
    "alto": "Alto (≈4-6x tokens)",
}
VERSAO_PROMPT_NIVEL = {"medio": "ins-m2", "alto": "ins-a2"}
MAX_TOKENS_NIVEL = {"baixo": 2048, "medio": 4096, "alto": 8192}
LIMITE_LINHAS_TABELA_ALTO = 300
ARQUIVO_FEEDBACK_IA = os.path.join(PASTA_APPDATA, "feedback_ia.jsonl")

EXEMPLO_ESTILO_IA = """EXEMPLO DE ESTILO (dados fictícios: NÃO copie nomes nem números, use só o formato e o tipo de raciocínio):
### Prioridades da semana
1. **Gatilho Distribuidora em risco na Campanha X:** a Distribuidora está em 43% do gatilho e, no ritmo atual, fecha em 76%; sem ele ninguém recebe, mesmo quem já bateu a meta individual. **Ação:** levar o número do gatilho para a reunião com os supervisores hoje e puxar volume nas equipes que mais faltam.
2. **Total acima da meta, mas só 1 de 23 bateu:** a Campanha Y paga por vendedor e o resultado depende de um único vendedor (95% do realizado). **Ação:** cobrar os 3 vendedores que estão entre 80% e 99%, que precisam de pouco para bater.
3. **SANTOS concentra o que falta:** a equipe responde por 41% de tudo o que falta e precisa de 120 un por dia útil, mas faz 60. **Ação:** revisar com o supervisor a carteira dos vendedores sem venda ainda esta semana."""


# ------------------------------------------------------------------------------
# CONTEXTO DE NEGÓCIO PARA A IA (todos os níveis): como premia, gatilho Distribuidora,
# vendedores no ritmo, concentração e dias úteis. Tudo calculado em Python.
# ------------------------------------------------------------------------------
FOCO_IA_MODELO = {
    "parcial": "Foco do modelo Parcial: equilíbrio entre resultado, ritmo, quem está indo bem e onde agir.",
    "atencao": "Foco do modelo Pontos de Atenção: riscos (gatilho Distribuidora, vendedores sem venda, concentração, "
               "grupos fora do ritmo) e o que fazer para corrigir.",
    "reta_final": "Foco do modelo Reta Final: quem converte rápido (perto da meta), quanto falta por dia útil e onde "
                  "cobrar nos poucos dias que restam.",
    "fechamento": "Foco do modelo Fechamento: resultado final, se o gatilho Distribuidora foi batido e o que foi pago. "
                  "Não fale de projeção, ritmo ou dias restantes.",
}


def _premia_da_campanha(nome_campanha):
    try:
        camps = _carregar_config_campanhas()["campanhas"]
        cfg = camps.get(nome_campanha)
        if not isinstance(cfg, dict):
            cfg = _herdar_config(nome_campanha, dict(camps))
        p = (cfg or {}).get("premia_por")
        return p if p in PREMIA_POR else "vendedor"
    except Exception:
        return "vendedor"


def _contexto_campanha_ia(pac, papel, cfg_ind=None, modelo="parcial"):
    """Linhas de contexto (texto simples) de uma campanha para o prompt."""
    linhas = []
    premia = pac.get("_premia") or _premia_da_campanha(pac.get("titulo", ""))
    linhas.append("Como a campanha premia: " + ("por vendedor (cada um pela própria meta individual)"
                                                if premia == "vendedor" else "pelo total (meta da equipe/empresa)") + ".")
    bm = _base_modelo(pac, cfg_ind)
    du_total, du_dec, du_rest, frac = _ritmo_info(pac.get("data_base"))
    if modelo != "fechamento" and du_total:
        linhas.append(f"Calendário: {du_dec} de {du_total} dias úteis decorridos; {du_rest} dias úteis restantes "
                      f"(já sem feriados e dias sem expediente).")
    if bm and not bm["com_meta"].empty:
        cm = bm["com_meta"]
        n_bat = int((cm["_pct"] >= 100).sum())
        txt = f"Vendedores com meta: {len(cm)}; já bateram: {n_bat}"
        if modelo != "fechamento" and 0 < frac < 1:
            no_ritmo = int(((cm["_pct"] >= 100) | (cm["_pct"] / frac >= 100)).sum())
            txt += f"; no ritmo de bater a própria meta: {no_ritmo}"
        linhas.append(txt + ".")
        base_nom = bm["base"][~bm["base"]["_vago"]]
        if bm["real_tot"] > 0 and len(base_nom) > 1:
            idx_top = base_nom["_real"].idxmax()
            share = float(base_nom.at[idx_top, "_real"]) / bm["real_tot"] * 100
            if share > LIMITE_CONCENTRACAO:
                linhas.append(f"Concentração: {base_nom.at[idx_top, '_nome']} responde por {_fmt_pct_1(share)} do "
                              f"realizado (risco: o resultado depende de 1 vendedor).")
    gats = _gatilhos_resolvidos(pac, bm) if pac.get("gatilho") else []
    if not gats:
        linhas.append("Meta Distribuidora (gatilho): não existe nesta campanha.")
    for g in gats:
        fq = g["fq"]
        rot = f" ({g['indicador']})" if g.get("indicador") else ""
        if g["batido"]:
            linhas.append(f"Meta Distribuidora (gatilho){rot}: BATIDA - {fq(g['real'])} de {fq(g['meta'])} "
                          f"({_fmt_pct_1(g['pct'])}). Prêmios liberados por esse critério.")
        else:
            txt = (f"Meta Distribuidora (gatilho){rot}: NÃO BATIDA - {fq(g['real'])} de {fq(g['meta'])} "
                   f"({_fmt_pct_1(g['pct'])}); faltam {fq(g['gap'])}")
            if modelo != "fechamento" and 0 < frac < 1:
                proj = g["pct"] / frac
                txt += f"; projeção no ritmo atual {_fmt_pct_1(proj)} ({'no ritmo' if proj >= 100 else 'FORA DO RITMO'})"
            linhas.append(txt + ". Sem o gatilho, ninguém recebe prêmio.")
    return linhas


def _texto_contexto_ia(pacotes, papel, config_insights, modelo):
    overrides = (config_insights or {}).get("overrides_camp") or {}
    blocos = []
    for p in pacotes:
        cfg_ind = (overrides.get(p.get("titulo")) or {}).get("indicadores")
        blocos.append(f"[{p.get('titulo', '')}]\n" + "\n".join(f"- {l}" for l in _contexto_campanha_ia(p, papel, cfg_ind, modelo)))
    return "\n\n".join(blocos)


def _regras_negocio_ia(modelo, n_campanhas):
    regras = [
        "META DISTRIBUIDORA (gatilho): quando existir e estiver FORA DO RITMO ou NÃO BATIDA, ela é o primeiro assunto e a "
        "primeira prioridade. Nunca diga que alguém ganhou, recebe ou garantiu prêmio enquanto o gatilho estiver pendente. "
        "No Fechamento, se o gatilho não foi batido, diga claramente que os prêmios não foram liberados.",
        "CAMPANHA QUE PREMIA POR VENDEDOR: não comemore o total da equipe/empresa acima da meta; o que importa é quantos "
        "vendedores bateram ou estão no ritmo de bater a própria meta e quem está perto. CAMPANHA QUE PREMIA PELO TOTAL: "
        "aí sim o total e a projeção são o principal.",
        "CONCENTRAÇÃO (um vendedor responde por mais da metade do realizado) é risco, não destaque positivo.",
        "Quando houver números por gerência/equipe (quanto falta e quanto precisa por dia útil), use-os para dizer ONDE "
        "agir e quem cobrar, e não só o número geral.",
        FOCO_IA_MODELO.get(modelo, FOCO_IA_MODELO["parcial"]),
        "Ao falar do resultado de uma campanha, gerência, equipe, vendedor ou do gatilho Distribuidora, diga sempre o "
        "ATINGIDO (realizado e % da meta) e QUANTO FALTA, com os números dos fatos (formato: \"está em X de Y (Z%); "
        "faltam W\"). Quando a meta já foi batida, diga o atingido e que bateu.",
        "Não cite contagens iguais a zero nem premiação de R$ 0,00.",
    ]
    if n_campanhas > 1:
        regras.append("HÁ VÁRIAS CAMPANHAS: as prioridades devem cruzar campanhas, da mais arriscada para a menos "
                      "arriscada (gatilho fora do ritmo e poucos vendedores no ritmo pesam mais). Diga sempre de qual "
                      "campanha está falando.")
    return "\n".join(f"- {r}" for r in regras)


def _leitor_ia(papel):
    if papel == "TRADE":
        return ("Time de Trade Marketing (visão consolidada da empresa, compara as gerências e cobra os gerentes)",
                'Escreva em terceira pessoa ("a empresa", "as gerências"), em tom de relatório executivo.',
                "cobrar gerentes, redirecionar verba/ação de trade para a gerência com maior gap, alinhar foco com o fornecedor")
    if papel == "GERENTE":
        return ("Gerente Regional de Vendas (compara equipes e cobra os supervisores)",
                'Escreva para ele em segunda pessoa ("sua regional"), sem citar o nome dele.',
                "cobrar supervisores, redistribuir carteira/visitas entre equipes, definir foco (positivação, mix, volume)")
    return ("Supervisor de Equipe (cobra os vendedores individualmente)",
            'Escreva para ele em segunda pessoa ("sua equipe"), sem citar o nome dele.',
            "cobrar vendedores um a um, acompanhar rota/visitas, priorizar clientes, focar em quem está perto da meta")


def calcular_fatos_extras_ia(pac, papel, cfg_ind=None):
    """Fatos adicionais (calculados em Python) para os níveis Médio e Alto. Só entram fatos com valor."""
    bm = _base_modelo(pac, cfg_ind)
    if not bm:
        return []
    fq, cm, nom = bm["fq"], bm["com_meta"], bm["nomeaveis"]
    data_ref = pac.get("data_base")
    du_total, du_dec, du_rest, frac = _ritmo_info(data_ref)
    col_g = {"TRADE": "_ger", "GERENTE": "_eq"}.get(papel)
    rot_g = {"TRADE": "gerência", "GERENTE": "equipe"}.get(papel)
    fatos = []
    gap_pos = cm["_gap"].sum() if not cm.empty else 0.0

    # 1) Concentração do que falta
    if gap_pos > 0:
        if col_g:
            g = cm.groupby(col_g).agg(meta=("_meta", "sum"), real=("_real", "sum"), gap=("_gap", "sum"))
            g = g[g["gap"] > 0].sort_values("gap", ascending=False)
            if len(g) >= 2:
                partes = [
                    f"{html.escape(str(k))} responde por {_fmt_pct_1(v['gap'] / gap_pos * 100)} do que falta "
                    f"(faltam {fq(v['gap'])}; está em {_fmt_pct_1(v['real'] / v['meta'] * 100 if v['meta'] else 0)})"
                    for k, v in g.head(3).iterrows()
                ]
                fatos.append(f"<strong>Concentração do que falta por {rot_g}:</strong> " + "; ".join(partes) + ".")
        top = nom[nom["_gap"] > 0].nlargest(3, "_gap")
        if len(cm) >= 4 and not top.empty:
            share = float(top["_gap"].sum()) / gap_pos * 100
            fatos.append(
                f"<strong>Concentração por vendedor:</strong> {len(top)} vendedor(es) respondem por "
                f"{_fmt_pct_1(share)} do que falta - "
                + "; ".join(f"{html.escape(r['_nome'])}{_ident_modelo(papel)(r)} (faltam {fq(r['_gap'])})" for _, r in top.iterrows())
                + "."
            )

    # 2) Necessário por dia útil x ritmo atual, por grupo
    if col_g and du_rest > 0 and du_dec > 0 and not cm.empty:
        g = cm.groupby(col_g).agg(meta=("_meta", "sum"), real=("_real", "sum"))
        g["gap"] = (g["meta"] - g["real"]).clip(lower=0)
        g = g[g["gap"] > 0]
        if not g.empty:
            g["precisa"] = g["gap"] / du_rest
            g["ritmo"] = g["real"] / du_dec
            g["razao"] = g["precisa"] / g["ritmo"].where(g["ritmo"] > 0)
            g = g.sort_values("razao", ascending=False, na_position="first").head(3)
            partes = [
                f"{html.escape(str(k))} precisa de {_fmt_por_dia(bm, v['precisa'])} por dia útil e vende hoje "
                f"{_fmt_por_dia(bm, v['ritmo'])} por dia útil"
                for k, v in g.iterrows()
            ]
            fatos.append(f"<strong>Necessário x ritmo atual ({du_rest} dias úteis restantes):</strong> " + "; ".join(partes) + ".")

    # 3) Perto da meta (ganho rápido)
    perto = nom[(nom["_pct"] >= 80) & (nom["_pct"] < 100)]
    if not perto.empty:
        fatos.append(
            f"<strong>Ganho rápido:</strong> {len(perto)} vendedor(es) entre 80% e 99% precisam de "
            f"{fq(float(perto['_gap'].sum()))} no total para bater a meta."
        )

    # 4) Sem venda com meta
    sem = cm[cm["_real"] <= 0]
    if not sem.empty and bm["meta_tot"] > 0:
        fatos.append(
            f"<strong>Sem venda:</strong> {len(sem)} de {len(cm)} vendedor(es) com meta ainda não venderam; "
            f"juntos têm {_fmt_pct_1(float(sem['_meta'].sum()) / bm['meta_tot'] * 100)} da meta."
        )

    # 5) Evolução desde a última foto (só quando existe foto anterior desta campanha)
    ev = _evolucao_desde_foto(bm, papel, pac.get("titulo", ""), data_ref)
    fatos += [ev[k] for k in ("resumo", "aceleraram", "travados", "grupos") if ev.get(k)]

    # 6) Cruzamento entre indicadores (ex.: fatura mas não positiva)
    df_v = pac.get("df_bruto_vendedores")
    try:
        inds = detectar_indicadores(df_v, bm["cols_num"]) if df_v is not None else []
    except Exception:
        inds = []
    if len(inds) >= 2 and 0 < frac <= 1:
        pcts = {}
        for ind in inds:
            m = extrair_serie_numerica(df_v[ind["meta"]]).fillna(0.0)
            r = extrair_serie_numerica(df_v[ind["real"]]).fillna(0.0)
            pcts[ind["nome"]] = (r / m.where(m > 0) * 100)
        nomes_ind = list(pcts.keys())
        for a in nomes_ind:
            for b in nomes_ind:
                if a == b:
                    continue
                cond = (pcts[a] >= frac * 100) & (pcts[b] < 50)
                n = int(cond.fillna(False).sum())
                if n > 0:
                    fatos.append(
                        f"<strong>Cruzamento de indicadores:</strong> {n} vendedor(es) estão em dia com o calendário "
                        f"em {html.escape(a)}, mas abaixo de 50% em {html.escape(b)}."
                    )
    return fatos


def _montar_fatos_com_id(insights_padronizados, pacotes, papel, config_insights, modelo="parcial"):
    """Numera os fatos (F1, F2...) por campanha: contexto de negócio + destaques calculados + fatos extras."""
    overrides = (config_insights or {}).get("overrides_camp") or {}
    fatos, n = [], 0
    secoes = [i for i in (insights_padronizados or []) if isinstance(i, dict)]
    titulos_pac = [p.get("titulo", "") for p in pacotes]
    for titulo in list(dict.fromkeys([s.get("titulo", "") for s in secoes] + titulos_pac)):
        pac_ctx = next((p for p in pacotes if p.get("titulo") == titulo), None)
        if pac_ctx is not None:
            cfg_ind_ctx = (overrides.get(titulo) or {}).get("indicadores")
            ja_tem_gatilho = any("Meta Distribuidora" in str(it) for sec in secoes if sec.get("titulo") == titulo
                                 for it in sec.get("itens", []))
            for l in _contexto_campanha_ia(pac_ctx, papel, cfg_ind_ctx, modelo):
                if ja_tem_gatilho and l.startswith("Meta Distribuidora"):
                    continue
                n += 1
                fatos.append({"id": f"F{n}", "camp": titulo, "txt": l})
        sub = ""
        for sec in [s for s in secoes if s.get("titulo") == titulo]:
            for it in sec.get("itens", []):
                if str(it).startswith(MARCADOR_SUBTITULO):
                    sub = _limpar_html_texto(str(it)[len(MARCADOR_SUBTITULO):])
                    continue
                n += 1
                txt = _limpar_html_texto(it)
                fatos.append({"id": f"F{n}", "camp": titulo, "txt": (f"({sub}) " if sub else "") + txt})
        pac = next((p for p in pacotes if p.get("titulo") == titulo), None)
        if pac is not None:
            cfg_ind = (overrides.get(titulo) or {}).get("indicadores")
            for it in calcular_fatos_extras_ia(pac, papel, cfg_ind):
                n += 1
                fatos.append({"id": f"F{n}", "camp": titulo, "txt": _limpar_html_texto(it)})
    return fatos


def _texto_fatos_com_id(fatos):
    blocos = []
    for camp in dict.fromkeys(f["camp"] for f in fatos):
        blocos.append(f"[{camp}]\n" + "\n".join(f"{f['id']}: {f['txt']}" for f in fatos if f["camp"] == camp))
    return "\n\n".join(blocos)


def _tirar_numeracao_lista(texto):
    return re.sub(r"(?m)^\s*(?:#+\s*)?\d{1,2}[.)]\s+", "", str(texto))


def _chamar_llm(provedor, api_key, modelo, prompt, json_saida=False, max_tokens=2048, preferir_forte=False):
    """Chama o provedor e devolve (texto, uso) com uso = {modelo, entrada, saida, total}."""
    if provedor == "gemini":
        st.session_state["_gemini_ultimo_uso"] = None
        texto = _chamar_gemini_com_fila(prompt, api_key, modelo, json_saida=json_saida, max_tokens=max_tokens,
                                        preferir_forte=preferir_forte)
        return texto, (st.session_state.get("_gemini_ultimo_uso") or {"modelo": modelo})
    if provedor == "openai":
        corpo = {"model": modelo, "messages": [{"role": "user", "content": prompt}], "temperature": 0.2,
                 "max_tokens": max_tokens}
        if json_saida:
            corpo["response_format"] = {"type": "json_object"}
        resp = requests.post("https://api.openai.com/v1/chat/completions",
                             headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
                             json=corpo, timeout=60)
        if not resp.ok:
            raise RuntimeError(f"OpenAI HTTP {resp.status_code}: {resp.text[:250]}")
        dados = resp.json()
        ch = dados.get("choices", [])
        texto = (ch[0].get("message", {}).get("content") or "").strip() if ch else ""
        u = dados.get("usage") or {}
        return texto, {"modelo": modelo, "entrada": u.get("prompt_tokens"), "saida": u.get("completion_tokens"),
                       "total": u.get("total_tokens")}
    if provedor == "claude":
        resp = requests.post("https://api.anthropic.com/v1/messages",
                             headers={"x-api-key": api_key, "anthropic-version": "2023-06-01",
                                      "Content-Type": "application/json"},
                             json={"model": modelo, "max_tokens": max_tokens, "temperature": 0.2,
                                   "messages": [{"role": "user", "content": prompt}]},
                             timeout=90)
        if not resp.ok:
            raise RuntimeError(f"Claude HTTP {resp.status_code}: {resp.text[:250]}")
        dados = resp.json()
        texto = "".join(b.get("text", "") for b in dados.get("content", []) if b.get("type") == "text").strip()
        u = dados.get("usage") or {}
        ent, sai = u.get("input_tokens"), u.get("output_tokens")
        return texto, {"modelo": modelo, "entrada": ent, "saida": sai,
                       "total": (ent or 0) + (sai or 0) if (ent or sai) else None}
    raise RuntimeError(f"Provedor desconhecido: {provedor}")


def _descrever_uso(uso):
    if not uso:
        return ""
    partes = [str(uso.get("modelo") or "")]
    def _mil(v):
        return f"{int(v):,}".replace(",", ".")
    if uso.get("total"):
        tok = f"{_mil(uso['total'])} tokens"
        if uso.get("entrada") is not None and uso.get("saida") is not None:
            tok += f" (entrada {_mil(uso['entrada'])}; saída {_mil(uso['saida'])})"
        partes.append(tok)
    return " · ".join(p for p in partes if p)


def _render_alto(dados, fatos, pacotes, insights_padrao):
    """Monta as seções a partir do JSON do nível Alto (IDs de fatos -> texto com os números do Python)."""
    mapa = {f["id"]: f for f in fatos}

    def textos(ids):
        return " ".join(html.escape(mapa[i]["txt"]) for i in ids if i in mapa)

    def limpo(t):
        return html.escape(str(t or "").strip())

    itens_p = []
    for p in (dados.get("prioridades") or [])[:3]:
        ids = [str(i).strip().upper() for i in (p.get("fatos") or [])]
        corpo = textos(ids)
        if not corpo:
            continue
        txt = f"<strong>{limpo(p.get('titulo'))}:</strong> {corpo}"
        if p.get("por_que"):
            txt += f" {limpo(p.get('por_que'))}"
        if p.get("acao"):
            txt += f" <strong>Ação:</strong> {limpo(p.get('acao'))}"
        itens_p.append(txt)
    if not itens_p:
        return []
    secoes = [{"titulo": "Prioridades da semana", "cor": "#0f172a", "itens": itens_p}]
    cores = {p.get("titulo", ""): p.get("cor_fundo") for p in pacotes}
    titulos_validos = list(cores.keys())
    for c in dados.get("contexto") or []:
        camp = str(c.get("campanha") or "")
        if camp not in titulos_validos:
            melhor = max(titulos_validos, key=lambda t: difflib.SequenceMatcher(None, normalizar_texto(t), normalizar_texto(camp)).ratio(),
                         default="")
            camp = melhor
        ids = [str(i).strip().upper() for i in (c.get("fatos") or [])]
        corpo = textos(ids)
        if not corpo or not camp:
            continue
        txt = corpo + (f" {limpo(c.get('comentario'))}" if c.get("comentario") else "")
        sec = next((s for s in secoes if s["titulo"] == camp), None)
        if sec is None:
            sec = {"titulo": camp, "cor": cores.get(camp) or "#64748b", "itens": []}
            secoes.append(sec)
        sec["itens"].append(txt)
    linha_elegivel = [i for i in (insights_padrao or []) if isinstance(i, str)][:1]
    return linha_elegivel + secoes


def _aprimorar_insights_nivel(papel, pacotes, insights_padronizados, config_insights, modelo, nivel,
                              provedor, api_key, modelo_llm):
    leitor, instrucao, alavancas = _leitor_ia(papel)
    fatos = _montar_fatos_com_id(insights_padronizados, pacotes, papel, config_insights, modelo)
    if not fatos:
        return insights_padronizados
    texto_fatos = _texto_fatos_com_id(fatos)
    titulos = " | ".join(p.get("titulo", "") for p in pacotes)
    texto_regras = "\n\n".join(
        t for t in (_texto_regras_para_prompt(p.get("titulo", ""), p.get("regras_mecanica")) for p in pacotes) if t
    ) or "(mecânica não disponível)"
    limite_tab = LIMITE_LINHAS_TABELA_ALTO if nivel == "alto" else LIMITE_LINHAS_TABELA_IA
    texto_tabelas = "\n\n".join(
        f"=== {p.get('titulo', '')} ===\n{tab}" for p in pacotes for tab in [_tabela_vendedores_para_ia(p, limite_tab)] if tab
    ) or "(sem tabela)"
    cabecalho = f"""Você é analista comercial da distribuidora Distribuidora e prepara o bloco de insights de um e-mail de acompanhamento de campanhas de incentivo.
Leitor: {leitor}. {instrucao}
Modelo do e-mail: {MODELOS_INSIGHT_EMAIL.get(modelo, MODELOS_INSIGHT_EMAIL["parcial"])}. {TOM_IA_MODELO.get(modelo, TOM_IA_MODELO["parcial"])}
Campanhas: {titulos}

REGRAS DE NEGÓCIO:
{_regras_negocio_ia(modelo, len(pacotes))}

{_texto_avaliacoes_ia(papel, [p.get("titulo", "") for p in pacotes])}TAREFA: escolha as 3 PRIORIDADES DESTA SEMANA para este leitor. Critério de escolha, nesta ordem: impacto no resultado (tamanho do que falta, concentração) > urgência (dias úteis restantes) > facilidade (quem está perto de bater). Combine fatos quando eles explicam juntos um problema (ex.: uma equipe com muito gap E vendedores sem venda). Cada prioridade tem: situação (com os números dos fatos), por que importa e uma ação concreta que o leitor consegue executar esta semana.
Alavancas deste leitor: {alavancas}.

REGRAS ESTRITAS:
1. Números só podem vir dos FATOS (ou das regras da mecânica). Não faça contas, não some, não arredonde de outro jeito e não crie números novos.
2. Nunca compare gerente/supervisor com vendedores e nunca trate a meta do gestor como meta individual.
3. Não use nomes de colunas da planilha, não cite premiação de R$ 0,00, não cite datas que não estejam nos fatos.
4. Sem saudação, despedida ou emojis."""

    if nivel == "medio":
        prompt = f"""{cabecalho}
5. Não escreva os códigos dos fatos (F1, F2...).
6. Responda SOMENTE nesta estrutura:
### Prioridades da semana
1. **<título curto>:** <situação e por que importa>. **Ação:** <ação concreta>.
2. ...
3. ...
### <nome exato de cada campanha, na ordem da lista>
- 1 a 2 tópicos curtos de contexto que não entraram nas prioridades

{EXEMPLO_ESTILO_IA}

FATOS (calculados somente com vendedores):
{texto_fatos}

REGRAS DA MECÂNICA:
{texto_regras}

TABELA DE VENDEDORES (só contexto, não calcule nada a partir dela):
{texto_tabelas}
"""
    else:
        prompt = f"""{cabecalho}
5. Os números do texto final serão inseridos pelo sistema a partir dos fatos que você indicar. Por isso, nos campos "titulo", "por_que", "acao" e "comentario" NÃO escreva números: escreva só palavras.
6. Responda SOMENTE com um JSON válido neste formato:
{{
  "prioridades": [
    {{"titulo": "título curto", "fatos": ["F3", "F7"], "por_que": "por que isso importa agora", "acao": "ação concreta para esta semana"}}
  ],
  "contexto": [
    {{"campanha": "nome exato da campanha", "fatos": ["F1"], "comentario": "leitura curta, opcional"}}
  ]
}}
- "prioridades": exatamente 3 itens (ou menos, se não houver fatos suficientes), cada um com 1 a 3 códigos de fatos.
- "contexto": até 2 itens por campanha com fatos que não entraram nas prioridades.

{EXEMPLO_ESTILO_IA}
(No JSON, o texto com números do exemplo acima seria montado pelo sistema a partir dos fatos escolhidos.)

FATOS (calculados somente com vendedores; use os códigos):
{texto_fatos}

REGRAS DA MECÂNICA (lidas da arte):
{texto_regras}

TABELA COMPLETA DE VENDEDORES (contexto para escolher, não calcule a partir dela):
{texto_tabelas}
"""

    # O arquivo .py tem quebras de linha do Windows (CRLF); no Windows elas entram no texto do prompt.
    # Normaliza para "\n" para a chave do cache ser a mesma em qualquer computador.
    prompt = prompt.replace("\r\n", "\n")
    chave_cache = _hash_texto(VERSAO_PROMPT_NIVEL[nivel], provedor, modelo_llm, prompt)
    hoje = datetime.now().strftime("%Y-%m-%d")
    rot_nivel = NIVEIS_IA[nivel].split(" (")[0]
    cache = _carregar_cache_ia()
    item = cache["insights"].get(chave_cache)
    if item:
        if item.get("usado_em") != hoje:
            item["usado_em"] = hoje
            _salvar_cache_ia(cache)
        if item.get("status") == "ok" and item.get("linhas"):
            uso_txt = _descrever_uso(item.get("uso"))
            _registrar_status_ia("cache", f"nível {rot_nivel}: reaproveitado (dados sem mudança desde "
                                          f"{item.get('criado_em', '?')}), sem gasto de tokens"
                                          + (f". Na geração: {uso_txt}." if uso_txt else "."))
            st.session_state["_ia_uso_ultimo"] = item.get("uso")
            return item["linhas"]
        _registrar_status_ia("padrao", f"nível {rot_nivel}: insight padronizado (a IA já havia sido descartada "
                                       f"para estes mesmos dados: {item.get('motivo', '')}).")
        return insights_padronizados

    def _guardar(status, linhas=None, motivo="", uso=None):
        c = _carregar_cache_ia()
        c["insights"][chave_cache] = {"status": status, "linhas": linhas or [], "motivo": motivo,
                                      "criado_em": hoje, "usado_em": hoje, "uso": uso or {}, "nivel": nivel}
        _salvar_cache_ia(c)

    try:
        texto, arq_claude = _resposta_claude_pronta(chave_cache)
        if texto is not None:
            uso = dict(USO_CLAUDE)
        elif modo_preparar_claude():
            _guardar_prompt_para_claude(chave_cache, f"ins-{nivel}", prompt,
                                        {"nivel": nivel, "visao": papel, "modelo_insight": modelo, "campanhas": titulos})
        else:
            texto, uso = _chamar_llm(provedor, api_key, modelo_llm, prompt, json_saida=(nivel == "alto"),
                                     max_tokens=MAX_TOKENS_NIVEL[nivel], preferir_forte=(nivel == "alto"))
        st.session_state["_ia_uso_ultimo"] = uso
        uso_txt = _descrever_uso(uso)
        texto_validacao = "\n".join([texto_fatos, titulos, texto_regras, texto_tabelas])
        if nivel == "medio":
            valido, motivo = _resposta_ia_valida(_tirar_numeracao_lista(texto), texto_validacao)
            if valido and re.search(r"\bF\d+\b", texto):
                valido, motivo = False, "a resposta citou códigos de fatos"
            linhas = _parse_resposta_ia_em_secoes(texto, pacotes, insights_padronizados) if valido else []
        else:
            dados = _parse_json_ia(texto)
            if not isinstance(dados, dict):
                valido, motivo, linhas = False, "JSON inválido", []
            else:
                textos_livres = " ".join(
                    str(x.get(k) or "") for lista in (dados.get("prioridades") or [], dados.get("contexto") or [])
                    for x in lista if isinstance(x, dict) for k in ("titulo", "por_que", "acao", "comentario")
                )
                n_fora = [n for n in _numeros_no_texto(textos_livres)
                          if not any(abs(n - a) <= 0.051 for a in _numeros_no_texto(texto_validacao))]
                if n_fora:
                    valido, motivo, linhas = False, f"número {n_fora[0]:g} escrito pela IA fora dos fatos", []
                else:
                    linhas = _render_alto(dados, fatos, pacotes, insights_padronizados)
                    valido, motivo = bool(linhas), "" if linhas else "nenhum fato válido indicado"
        if not valido:
            if arq_claude:
                _finalizar_resposta_claude(arq_claude, motivo)
                _registrar_status_ia("padrao", f"nível {rot_nivel}: resposta do Claude recusada ({motivo}); "
                                               "arquivo mantido para corrigir.")
                return insights_padronizados
            _guardar("rejeitado", motivo=motivo, uso=uso)
            _registrar_status_ia("padrao", f"nível {rot_nivel}: resposta descartada ({motivo}); usando o insight "
                                           f"padronizado." + (f" Gasto: {uso_txt}." if uso_txt else ""))
            return insights_padronizados
        _guardar("ok", linhas=linhas, uso=uso)
        _finalizar_resposta_claude(arq_claude)
        _registrar_status_ia("nova", f"nível {rot_nivel}: gerado agora ({uso_txt or provedor}) e guardado para reaproveitar.")
        return linhas
    except PreparadoParaClaude:
        _registrar_status_ia("padrao", f"nível {rot_nivel}: {MSG_PREPARADO_CLAUDE}")
        return insights_padronizados
    except Exception as e_ia:
        _registrar_status_ia("padrao", f"nível {rot_nivel}: erro na API ({provedor}): {e_ia}. Usando o insight padronizado.")
        return insights_padronizados


def registrar_feedback_ia(voto, contexto, linhas, comentario=""):
    """Grava 👍/👎 só no computador do usuário (%APPDATA%), para ajustar os prompts depois."""
    try:
        os.makedirs(PASTA_APPDATA, exist_ok=True)
        texto = "\n".join(
            (f"[{i.get('titulo', '')}] " + " | ".join(_limpar_html_texto(x) for x in i.get("itens", [])))
            if isinstance(i, dict) else _limpar_html_texto(i)
            for i in (linhas or [])
        )
        reg = dict(contexto or {}, voto=voto, comentario=str(comentario or ""), texto=texto,
                   em=datetime.now().strftime("%Y-%m-%d %H:%M"))
        with open(ARQUIVO_FEEDBACK_IA, "a", encoding="utf-8") as f:
            f.write(json.dumps(reg, ensure_ascii=False) + "\n")
        return True
    except Exception:
        return False


def _formatar_lista_nomes_faixa(df_faixa, col_val, tipo_col_val, limite_nomes=5):
    df_ord = df_faixa.sort_values(by=col_val, ascending=False)
    itens = [
        f"{html.escape(extrair_nome_pessoa_limpo(r['VENDEDOR']))} ({formatar_valor_unico(r[col_val], tipo_col_val)})"
        for _, r in df_ord.head(limite_nomes).iterrows()
    ]
    extra = f" +{len(df_ord) - limite_nomes}" if len(df_ord) > limite_nomes else ""
    return ", ".join(itens) + extra

def _gerar_insights_automatico_padrao(papel, pacotes_pessoa):
    insights = []
    proximos_meta = []
    destaques_lideranca = []
    total_premios = 0.0
    tem_premio = False

    for pac in pacotes_pessoa:
        df_bruto = pac["df_bruto_vendedores"]
        cols_num = pac["cols_num"]
        titulo_camp = pac["titulo"]
        if df_bruto.empty or not cols_num:
            continue

        # Fatos de meta x realizado já calculados em gerar_insights_destinatario (só Gerente/Supervisor)
        fatos_camp = (pac.get("_fatos") or []) if papel in ("GERENTE", "SUPERVISOR") else []

        for col in cols_num:
            tipo = tipo_coluna(col, df_bruto[col])
            s_num = extrair_serie_numerica(df_bruto[col]).dropna()
            if s_num.empty:
                continue

            if tipo == "moeda" and "PREMI" in normalizar_texto(col):
                soma_p = float(s_num.sum())
                if soma_p > 0:
                    total_premios += soma_p
                    tem_premio = True

            if tipo == "pct" and not fatos_camp:
                if papel in ("GERENTE", "SUPERVISOR") and "VENDEDOR" in df_bruto.columns:
                    df_tmp = df_bruto.copy()
                    df_tmp["_pct"] = extrair_serie_numerica(df_tmp[col])
                    zona_quase = df_tmp[(df_tmp["_pct"] >= 0.75) & (df_tmp["_pct"] < 1.0)]
                    if not zona_quase.empty:
                        nomes_q = _formatar_lista_nomes_faixa(zona_quase, "_pct", "pct", limite_nomes=4)
                        proximos_meta.append(
                            f"<strong>{html.escape(titulo_camp)}</strong> ({html.escape(col)}): "
                            f"{len(zona_quase)} vendedor(es) entre 75% e 99% - {nomes_q}."
                        )
                    idx_top = df_tmp["_pct"].idxmax()
                    if pd.notna(idx_top):
                        val_top = df_tmp.loc[idx_top, "_pct"]
                        nome_top = extrair_nome_pessoa_limpo(df_tmp.loc[idx_top, "VENDEDOR"])
                        if val_top > 0:
                            destaques_lideranca.append(
                                f"<strong>{html.escape(titulo_camp)}</strong>: liderança com {html.escape(nome_top)} ({val_top*100:.1f}%)."
                            )
                else:
                    val_ind = float(s_num.iloc[0])
                    if 0.75 <= val_ind < 1.0:
                        falta_pct = (1.0 - val_ind) * 100
                        insights.append(
                            f"<strong>Reta final em {html.escape(titulo_camp)}:</strong> "
                            f"você está em <strong>{val_ind*100:.1f}%</strong> ({html.escape(col)}) - "
                            f"faltam apenas <strong>{falta_pct:.1f} p.p.</strong> para atingir 100%."
                        )
                    elif val_ind >= 1.0:
                        insights.append(
                            f"<strong>Meta batida em {html.escape(titulo_camp)}:</strong> "
                            f"você alcançou <strong>{val_ind*100:.1f}%</strong> ({html.escape(col)})."
                        )

    if tem_premio and total_premios > 0:
        val_fmt = formatar_valor_unico(total_premios, "moeda")
        lbl = "Premiação acumulada do time" if papel in ("GERENTE", "SUPERVISOR") else "Sua premiação acumulada"
        insights.append(f"<strong>{lbl}:</strong> <strong>{val_fmt}</strong>.")
    if proximos_meta:
        insights.append("<strong>Foco de aceleração:</strong> " + " | ".join(proximos_meta[:3]))
    if destaques_lideranca and papel in ("GERENTE", "SUPERVISOR"):
        insights.append("<strong>Destaques do time:</strong> " + " | ".join(destaques_lideranca[:2]))

    return insights

def _gerar_insights_legado(papel, nome_pessoa, pacotes_pessoa, config_insights=None):
    insights = []
    if not pacotes_pessoa:
        return insights

    total_camps = len(pacotes_pessoa)
    if papel == "GERENTE":
        insights.append(f"Sua regional está elegível em <strong>{total_camps} campanha(s)</strong> ativa(s) neste ciclo.")
    elif papel == "SUPERVISOR":
        insights.append(f"Sua equipe participa de <strong>{total_camps} campanha(s)</strong> elegível(is) neste acompanhamento.")
    else:
        insights.append(f"Você possui resultados apurados em <strong>{total_camps} campanha(s)</strong> elegível(is).")

    config_insights = config_insights or {}
    modo_global = config_insights.get("modo", MODOS_INSIGHT[0])
    col_a_global = config_insights.get("col_a", "")
    col_b_global = config_insights.get("col_b", "")
    overrides_camp = config_insights.get("overrides_camp", {})

    if modo_global == MODOS_INSIGHT[0] and not overrides_camp:
        insights.extend(_gerar_insights_automatico_padrao(papel, pacotes_pessoa))
        return insights

    for pac in pacotes_pessoa:
        titulo_camp = pac["titulo"]
        df_bruto = pac["df_bruto_vendedores"]
        cols_num = pac["cols_num"]
        if df_bruto.empty or not cols_num:
            continue

        cfg_c = overrides_camp.get(titulo_camp, {})
        modo = cfg_c.get("modo", modo_global)
        col_a = cfg_c.get("col_a", col_a_global)
        col_b = cfg_c.get("col_b", col_b_global)

        # A escolha do usuário sempre aparece. Só é omitida quando repetiria exatamente
        # o "Resultado" (meta x realizado) já mostrado pelos fatos de Gerente/Supervisor.
        if pac.get("_fatos"):
            cols_meta_real = set(c for c in _detectar_colunas_meta_realizado(df_bruto, cols_num) if c)
            if modo == MODOS_INSIGHT[1] and col_a in cols_meta_real and col_b in cols_meta_real:
                continue
            if modo == MODOS_INSIGHT[4] and col_a in cols_meta_real:
                continue

        if modo == MODOS_INSIGHT[0]:
            insights.extend(_gerar_insights_automatico_padrao(papel, [pac]))
            continue

        if not col_a or col_a not in cols_num:
            insights.extend(_gerar_insights_automatico_padrao(papel, [pac]))
            continue

        s_a = extrair_serie_numerica(df_bruto[col_a]).dropna()
        if s_a.empty:
            continue
        tipo_a = tipo_coluna(col_a, df_bruto[col_a])

        if modo == MODOS_INSIGHT[1]:
            if not col_b or col_b not in cols_num or col_b == col_a:
                insights.extend(_gerar_insights_automatico_padrao(papel, [pac]))
                continue

            s_b = extrair_serie_numerica(df_bruto[col_b]).dropna()
            if s_b.empty:
                continue

            soma_a = float(s_a.mean() if tipo_a == "pct" else s_a.sum())
            tipo_b = tipo_coluna(col_b, df_bruto[col_b])
            soma_b = float(s_b.mean() if tipo_b == "pct" else s_b.sum())
            diff = soma_a - soma_b
            ating_rel = (soma_a / soma_b * 100.0) if soma_b != 0 else 0.0

            fmt_a = formatar_valor_unico(soma_a, tipo_a)
            fmt_b = formatar_valor_unico(soma_b, tipo_b)
            fmt_diff = formatar_valor_unico(abs(diff), tipo_a)

            if papel in ("GERENTE", "SUPERVISOR") and "VENDEDOR" in df_bruto.columns:
                df_cmp = df_bruto.copy()
                df_cmp["_a"] = extrair_serie_numerica(df_cmp[col_a]).fillna(0.0)
                df_cmp["_b"] = extrair_serie_numerica(df_cmp[col_b]).fillna(0.0)
                superaram = int((df_cmp["_a"] >= df_cmp["_b"]).sum())
                total_v = len(df_cmp)
                status_gap = (
                    f"superando em <strong>+{fmt_diff}</strong>"
                    if diff >= 0
                    else f"faltando <strong>{fmt_diff}</strong> para igualar"
                )
                insights.append(
                    f"<strong>{html.escape(titulo_camp)} ({html.escape(col_a)} vs {html.escape(col_b)}):</strong> "
                    f"<strong>{fmt_a}</strong> contra <strong>{fmt_b}</strong> ({ating_rel:.1f}%), {status_gap} "
                    f"({superaram} de {total_v} linha(s) com {html.escape(col_a)} &ge; {html.escape(col_b)})."
                )
            else:
                status_gap = (
                    f"você superou em <strong>+{fmt_diff}</strong>!"
                    if diff >= 0
                    else f"faltam <strong>{fmt_diff}</strong> para alcançar."
                )
                insights.append(
                    f"<strong>{html.escape(titulo_camp)} ({html.escape(col_a)} vs {html.escape(col_b)}):</strong> "
                    f"você está com <strong>{fmt_a}</strong> frente a <strong>{fmt_b}</strong> ({ating_rel:.1f}%) - {status_gap}"
                )

        elif modo == MODOS_INSIGHT[2]:
            if papel in ("GERENTE", "SUPERVISOR") and "VENDEDOR" in df_bruto.columns:
                df_rk = df_bruto.assign(_val=extrair_serie_numerica(df_bruto[col_a])).dropna(subset=["_val"])
                df_rk = df_rk[df_rk["_val"] > 0].sort_values(by="_val", ascending=False).head(3)
                if not df_rk.empty:
                    podio = [
                        f"{i+1}º {html.escape(extrair_nome_pessoa_limpo(r['VENDEDOR']))} ({formatar_valor_unico(r['_val'], tipo_a)})"
                        for i, (_, r) in enumerate(df_rk.iterrows())
                    ]
                    insights.append(
                        f"<strong>Melhores em {html.escape(titulo_camp)} ({html.escape(col_a)}):</strong> "
                        + " · ".join(podio)
                    )
            else:
                val_ind = float(s_a.iloc[0])
                insights.append(
                    f"<strong>Seu desempenho em {html.escape(titulo_camp)} ({html.escape(col_a)}):</strong> "
                    f"<strong>{formatar_valor_unico(val_ind, tipo_a)}</strong>."
                )

        elif modo == MODOS_INSIGHT[3]:
            col_pct_usada = col_a
            tipo_efetivo = tipo_a
            if tipo_a != "pct":
                cols_pct_camp = [c for c in cols_num if tipo_coluna(c, df_bruto[c]) == "pct"]
                if cols_pct_camp:
                    col_pct_usada = cols_pct_camp[0]
                    tipo_efetivo = "pct"
                else:
                    val_max = float(s_a.max())
                    if val_max > 0 and papel in ("GERENTE", "SUPERVISOR") and "VENDEDOR" in df_bruto.columns:
                        df_rf = df_bruto.assign(_val=extrair_serie_numerica(df_bruto[col_a])).dropna(subset=["_val"])
                        df_rf["_rel"] = (df_rf["_val"] / val_max) * 100.0
                        faixas_rel = [
                            ("Faixa Alta (75% a 100% do topo)", df_rf[df_rf["_rel"] >= 75.0], True),
                            ("Faixa Intermediária (40% a 74%)", df_rf[(df_rf["_rel"] >= 40.0) & (df_rf["_rel"] < 75.0)], True),
                            ("Faixa Inicial (acima de 0)", df_rf[(df_rf["_rel"] > 0.0) & (df_rf["_rel"] < 40.0)], False),
                            ("Zerados", df_rf[df_rf["_rel"] <= 0.0], False),
                        ]
                        blocos = []
                        for rotulo_f, df_sub, mostrar_nomes in faixas_rel:
                            if len(df_sub) == 0:
                                continue
                            if mostrar_nomes:
                                nomes_str = _formatar_lista_nomes_faixa(df_sub, "_val", tipo_a, limite_nomes=4)
                                blocos.append(f"<strong>{rotulo_f}:</strong> {len(df_sub)} vend. ({nomes_str})")
                            else:
                                blocos.append(f"<strong>{rotulo_f}:</strong> {len(df_sub)} vend.")
                        if blocos:
                            insights.append(
                                f"<strong>Distribuição {html.escape(titulo_camp)} ({html.escape(col_a)} - métrica de valor):</strong><br>"
                                + "<br>".join(f"&nbsp;&nbsp;&bull; {b}" for b in blocos)
                            )
                    continue

            if papel in ("GERENTE", "SUPERVISOR") and "VENDEDOR" in df_bruto.columns:
                df_rf = df_bruto.assign(_val=extrair_serie_numerica(df_bruto[col_pct_usada])).dropna(subset=["_val"])
                df_rf["_pct100"] = df_rf["_val"] * 100.0

                faixas_def = [
                    ("100%+ (Meta batida)", df_rf[df_rf["_pct100"] >= 100.0], True),
                    ("75% a 99% (Quase lá)", df_rf[(df_rf["_pct100"] >= 75.0) & (df_rf["_pct100"] < 100.0)], True),
                    ("50% a 74% (Em evolução)", df_rf[(df_rf["_pct100"] >= 50.0) & (df_rf["_pct100"] < 75.0)], True),
                    ("1% a 49% (Iniciando)", df_rf[(df_rf["_pct100"] > 0.0) & (df_rf["_pct100"] < 50.0)], False),
                    ("0% (Sem pontuação)", df_rf[df_rf["_pct100"] <= 0.0], False),
                ]

                blocos_faixas = []
                for rotulo_f, df_sub, mostrar_nomes in faixas_def:
                    qtd_f = len(df_sub)
                    if qtd_f == 0:
                        continue
                    if mostrar_nomes:
                        nomes_str = _formatar_lista_nomes_faixa(df_sub, "_val", tipo_efetivo, limite_nomes=4)
                        blocos_faixas.append(f"<strong>{rotulo_f}:</strong> {qtd_f} vend. ({nomes_str})")
                    else:
                        blocos_faixas.append(f"<strong>{rotulo_f}:</strong> {qtd_f} vend.")

                if blocos_faixas:
                    insights.append(
                        f"<strong>Funil {html.escape(titulo_camp)} ({html.escape(col_pct_usada)}):</strong><br>"
                        + "<br>".join(f"&nbsp;&nbsp;&bull; {b}" for b in blocos_faixas)
                    )
            else:
                s_pct_ind = extrair_serie_numerica(df_bruto[col_pct_usada]).dropna()
                if not s_pct_ind.empty:
                    val_ind = float(s_pct_ind.iloc[0])
                    pct_ind = val_ind * 100.0
                    if pct_ind >= 100.0:
                        faixa_txt = "Faixa 100%+ (Meta atingida)"
                    elif pct_ind >= 75.0:
                        faixa_txt = f"Faixa 75% a 99% (faltam {100.0 - pct_ind:.1f} p.p. para 100%)"
                    elif pct_ind >= 50.0:
                        faixa_txt = f"Faixa 50% a 74% (faltam {75.0 - pct_ind:.1f} p.p. para entrar na reta final)"
                    elif pct_ind > 0.0:
                        faixa_txt = "Faixa 1% a 49% (acelere para alcançar os 50%)"
                    else:
                        faixa_txt = "Faixa 0% (oportunidade aberta para positivar)"

                    insights.append(
                        f"<strong>{html.escape(titulo_camp)} ({html.escape(col_pct_usada)}):</strong> "
                        f"<strong>{formatar_valor_unico(val_ind, 'pct')}</strong> - {faixa_txt}."
                    )

        elif modo == MODOS_INSIGHT[4]:
            total_col = float(s_a.mean() if tipo_a == "pct" else s_a.sum())
            if abs(total_col) < 1e-9:
                continue  # acumulado zerado não é insight
            media_col = float(s_a.mean())
            fmt_tot = formatar_valor_unico(total_col, tipo_a)
            fmt_med = formatar_valor_unico(media_col, tipo_a)
            if papel in ("GERENTE", "SUPERVISOR"):
                insights.append(
                    f"<strong>Acumulado {html.escape(titulo_camp)} ({html.escape(col_a)}):</strong> "
                    f"total de <strong>{fmt_tot}</strong> (média de <strong>{fmt_med}</strong> por vendedor)."
                )
            else:
                insights.append(
                    f"<strong>Seu acumulado em {html.escape(titulo_camp)} ({html.escape(col_a)}):</strong> "
                    f"<strong>{fmt_tot}</strong>."
                )

    return insights

# ==============================================================================
# MODELOS DE INSIGHT (PARCIAL / PONTOS DE ATENÇÃO / RETA FINAL / FECHAMENTO)
# ==============================================================================
MODELOS_INSIGHT_EMAIL = {
    "parcial": "Parcial de Acompanhamento",
    "atencao": "Pontos de Atenção",
    "reta_final": "Aceleração / Reta Final",
    "fechamento": "Fechamento / Premiação",
}
TEXTOS_MODELO = {
    "parcial": (
        "Segue a atualização parcial das campanhas vigentes da sua carteira.\n"
        "Acompanhe os indicadores abaixo e alinhe as prioridades da semana com o time."
    ),
    "atencao": (
        "Seguem os pontos que exigem atenção nas campanhas vigentes.\n"
        "Priorize os casos abaixo para recuperar o resultado ainda dentro do período."
    ),
    "reta_final": (
        "Estamos na reta final de apuração das campanhas deste ciclo!\n"
        "Confira quem está próximo de bater a meta e foque na conversão desses casos."
    ),
    "fechamento": (
        "Confira o resultado consolidado das campanhas do período.\n"
        "Parabéns aos destaques que atingiram os objetivos!"
    ),
}
TOM_IA_MODELO = {
    "parcial": "Tom: acompanhamento objetivo e equilibrado.",
    "atencao": "Tom: direto e cobrador, focado no que precisa de ação imediata; sem elogios.",
    "reta_final": "Tom: motivador e prático, focado em converter quem está perto de bater.",
    "fechamento": "Tom: reconhecimento do resultado final, citando quem bateu e o que faltou para os demais.",
}
LIMITE_NOMES_MODELO = 5

# ---------------- Histórico (fotos por data dos dados) ----------------
PASTA_HISTORICO = os.path.join(PASTA_APPDATA, "historico")
DIAS_MANTER_HISTORICO_APOS_SAIR = 60
JANELA_COMPARACAO_DIAS = (5, 10)  # foto de referência: entre 5 e 10 dias antes (alvo: 7)


def _arquivo_historico(nome_camp):
    slug = re.sub(r"[^A-Z0-9]+", "_", normalizar_texto(nome_camp))[:60].strip("_")
    return os.path.join(PASTA_HISTORICO, f"{slug}_{_hash_texto(nome_camp)[:8]}.json")


def _carregar_historico(nome_camp):
    try:
        with open(_arquivo_historico(nome_camp), "r", encoding="utf-8") as f:
            dados = json.load(f)
        if not isinstance(dados, dict) or not isinstance(dados.get("fotos"), dict):
            raise ValueError
        return dados
    except Exception:
        return {"campanha": nome_camp, "fotos": {}, "ultima_vez_vista": ""}


def _salvar_historico(nome_camp, dados):
    try:
        os.makedirs(PASTA_HISTORICO, exist_ok=True)
        arq = _arquivo_historico(nome_camp)
        tmp = arq + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False)
        os.replace(tmp, arq)
    except Exception:
        pass


def registrar_foto_campanha(nome_camp, df_enr, ancoras, data_base):
    """Guarda uma foto dos números dos vendedores na data dos dados (1 por data; a última do dia vale)."""
    if df_enr is None or df_enr.empty or "COD" not in df_enr.columns or not data_base:
        return
    cols_num = [c for c in df_enr.columns if c not in ancoras and pd.api.types.is_numeric_dtype(df_enr[c])]
    if not cols_num:
        return
    vend = filtrar_base_para_totais(df_enr, apenas_vendedores=True)
    registros = {}
    for _, r in vend.iterrows():
        cod = str(r["COD"]).strip()
        if not cod:
            continue
        registros[cod] = {c: (None if pd.isna(r[c]) else float(r[c])) for c in cols_num}
    if not registros:
        return
    assinatura = _hash_texto(json.dumps(registros, sort_keys=True))
    chave_sessao = f"_foto_{_hash_texto(nome_camp, data_base)[:12]}"
    if st.session_state.get(chave_sessao) == assinatura:
        return
    hist = _carregar_historico(nome_camp)
    hist["campanha"] = nome_camp
    hist["fotos"][data_base.isoformat()] = {
        "salva_em": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "vendedores": registros,
    }
    hist["ultima_vez_vista"] = date.today().isoformat()
    _salvar_historico(nome_camp, hist)
    st.session_state[chave_sessao] = assinatura


def limpar_historico_antigo(campanhas_ativas):
    """Mantém o histórico enquanto a campanha estiver na pasta; apaga 60 dias depois que ela sair."""
    if st.session_state.get("_historico_limpo_hoje") == date.today().isoformat():
        return
    st.session_state["_historico_limpo_hoje"] = date.today().isoformat()
    if not os.path.isdir(PASTA_HISTORICO):
        return
    ativas = set(campanhas_ativas)
    hoje = date.today()
    for nome_arq in os.listdir(PASTA_HISTORICO):
        if not nome_arq.endswith(".json"):
            continue
        caminho = os.path.join(PASTA_HISTORICO, nome_arq)
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                dados = json.load(f)
            camp = dados.get("campanha", "")
            if camp in ativas:
                if dados.get("ultima_vez_vista") != hoje.isoformat():
                    dados["ultima_vez_vista"] = hoje.isoformat()
                    _salvar_historico(camp, dados)
                continue
            vista = dados.get("ultima_vez_vista") or ""
            if vista and (hoje - date.fromisoformat(vista)).days > DIAS_MANTER_HISTORICO_APOS_SAIR:
                os.remove(caminho)
        except Exception:
            continue


def obter_foto_referencia(nome_camp, data_base):
    """Foto real da MESMA campanha entre 5 e 10 dias antes (mais perto de 7). Sem foto: None (nada é estimado)."""
    if not data_base:
        return None
    fotos = _carregar_historico(nome_camp).get("fotos", {})
    candidatas = []
    for d_txt, foto in fotos.items():
        try:
            d = date.fromisoformat(d_txt)
        except ValueError:
            continue
        dias = (data_base - d).days
        if JANELA_COMPARACAO_DIAS[0] <= dias <= JANELA_COMPARACAO_DIAS[1]:
            candidatas.append((abs(dias - 7), -d.toordinal(), d, foto))
    if not candidatas:
        return None
    _, _, d, foto = min(candidatas, key=lambda x: (x[0], x[1]))
    return d, foto.get("vendedores", {})


def _evolucao_desde_foto(bm, papel, nome_camp, data_base):
    """Compara com a foto de referência. Só vendedores presentes nas duas fotos e com a mesma meta."""
    ref = obter_foto_referencia(nome_camp, data_base)
    if not ref:
        return {}
    d_ref, vend_ref = ref
    dref = d_ref.strftime("%d/%m")
    fq = bm["fq"]
    cm = bm["com_meta"]
    linhas_comp = []
    for idx, r in cm.iterrows():
        ant = vend_ref.get(r["_cod"])
        if not ant:
            continue
        meta_ant, real_ant = ant.get(bm["col_meta"]), ant.get(bm["col_real"])
        if meta_ant is None or real_ant is None or meta_ant <= 0:
            continue
        if abs(meta_ant - r["_meta"]) > max(0.005 * r["_meta"], 0.5):
            continue  # meta mudou entre as fotos: fora da comparação
        linhas_comp.append({
            "idx": idx, "delta": r["_real"] - real_ant,
            "pp": r["_pct"] - real_ant / meta_ant * 100, "meta": r["_meta"], "real_ant": real_ant,
        })
    if not linhas_comp:
        return {}
    comp = pd.DataFrame(linhas_comp).set_index("idx")
    cmc = cm.loc[comp.index].join(comp)
    soma_meta = float(cmc["_meta"].sum())
    delta_tot = float(cmc["delta"].sum())
    pp_tot = (float(cmc["_real"].sum()) - float(cmc["real_ant"].sum())) / soma_meta * 100 if soma_meta else 0.0
    sinal = "+" if delta_tot >= 0 else "-"
    out = {
        "resumo": (
            f"<strong>Evolução desde {dref}:</strong> {sinal}{fq(abs(delta_tot))} realizados "
            f"({sinal}{_fmt_pct_1(abs(pp_tot))[:-1]} pontos de % da meta), considerando {len(cmc)} vendedor(es) "
            f"com dados nas duas datas."
        )
    }
    ident = (lambda r: f" ({html.escape(r['_eq'])})") if papel in ("TRADE", "GERENTE") else (lambda r: "")
    acel = cmc[(cmc["delta"] > 0) & (~cmc["_vago"])].sort_values("delta", ascending=False).head(LIMITE_NOMES_MODELO)
    if not acel.empty:
        out["aceleraram"] = (
            f"<strong>Quem mais acelerou desde {dref}:</strong> "
            + "; ".join(f"{html.escape(r['_nome'])}{ident(r)}: +{fq(r['delta'])}" for _, r in acel.iterrows()) + "."
        )
    trav = cmc[(cmc["delta"] <= 0) & (cmc["_pct"] < 100) & (~cmc["_vago"])].sort_values("_meta", ascending=False)
    if not trav.empty:
        nomes = ", ".join(f"{html.escape(r['_nome'])}{ident(r)}" for _, r in trav.head(LIMITE_NOMES_MODELO).iterrows())
        extra = f" e mais {len(trav) - LIMITE_NOMES_MODELO}" if len(trav) > LIMITE_NOMES_MODELO else ""
        out["travados"] = (
            f"<strong>Sem nenhuma venda nova desde {dref}:</strong> {len(trav)} vendedor(es) abaixo da meta - {nomes}{extra}."
        )
    col_g = {"TRADE": "_ger", "GERENTE": "_eq"}.get(papel)
    if col_g:
        g = cmc.groupby(col_g).agg(meta=("_meta", "sum"), real=("_real", "sum"), ant=("real_ant", "sum"))
        g = g[g["meta"] > 0]
        if len(g) >= 2:
            g["pp"] = (g["real"] - g["ant"]) / g["meta"] * 100
            g = g.sort_values("pp", ascending=False)
            rot = "gerência" if papel == "TRADE" else "equipe"
            out["grupos"] = (
                f"<strong>Evolução por {rot} desde {dref} (pontos de % da meta):</strong> "
                + " · ".join(f"{html.escape(str(k))} {'+' if v['pp'] >= 0 else '-'}{_fmt_pct_1(abs(v['pp']))[:-1]}" for k, v in g.iterrows())
                + "."
            )
    return out


# ---------------- Base comum dos modelos ----------------
def _base_modelo(pac, cfg_ind):
    df_v = pac.get("df_bruto_vendedores")
    cols_num = pac.get("cols_num", [])
    if df_v is None or df_v.empty or not cols_num:
        return None
    cfg_ind = cfg_ind or {}
    manual = [
        m for m in (cfg_ind.get("manual") or [])
        if m.get("meta") in df_v.columns and m.get("real") in df_v.columns and m.get("meta") != m.get("real")
    ]
    inds = (
        [{"nome": (m.get("nome") or str(m["real"]).title()).strip(), "meta": m["meta"], "real": m["real"]} for m in manual]
        if manual else detectar_indicadores(df_v, cols_num)
    )
    if not inds:
        return None
    escolhidos = [i for i in inds if i["nome"] in (cfg_ind.get("selecionados") or [])] or inds
    principal = next((i for i in escolhidos if i["nome"] == cfg_ind.get("principal")), escolhidos[0])
    col_meta, col_real = principal["meta"], principal["real"]
    tipo_real = tipo_coluna(col_real, df_v[col_real])
    unidade = pac.get("_unidade") or _rotulo_unidade(col_real)
    if str(pac.get("_unidade") or "").strip().upper() in ("R$", "RS", "REAIS"):
        tipo_real, unidade = "moeda", ""

    def fq(v):
        return _fmt_qtd(v, tipo_real, unidade)

    def txt_col(col, vazio=""):
        return (df_v[col].fillna("").astype(str).str.strip().replace("", vazio) if col in df_v.columns
                else pd.Series([vazio] * len(df_v), index=df_v.index))

    base = df_v.copy()
    base["_meta"] = extrair_serie_numerica(base[col_meta]).fillna(0.0)
    base["_real"] = extrair_serie_numerica(base[col_real]).fillna(0.0)
    nomes_brutos = txt_col("VENDEDOR")
    base["_nome"] = nomes_brutos.apply(extrair_nome_pessoa_limpo)
    base["_vago"] = nomes_brutos.apply(lambda x: "VAGO" in normalizar_texto(x))
    base["_eq"] = txt_col("EQUIPE", "Sem equipe")
    base["_ger"] = txt_col("GERENCIA", "Sem gerência")
    base["_cod"] = txt_col("COD")
    com_meta = base[base["_meta"] > 0].copy()
    com_meta["_pct"] = com_meta["_real"] / com_meta["_meta"] * 100
    com_meta["_gap"] = (com_meta["_meta"] - com_meta["_real"]).clip(lower=0)
    return {
        "base": base, "com_meta": com_meta, "nomeaveis": com_meta[~com_meta["_vago"]],
        "fq": fq, "tipo_real": tipo_real, "unidade": unidade, "col_meta": col_meta, "col_real": col_real,
        "nome_ind": principal["nome"] if len(escolhidos) > 1 else "",
        "meta_tot": float(base["_meta"].sum()), "real_tot": float(base["_real"].sum()),
        "cols_num": cols_num,
    }


def _ritmo_info(data_ref):
    du_total, du_dec = calcular_ritmo_dias_uteis(data_ref)
    frac = (du_dec / du_total) if du_total else 0.0
    return du_total, du_dec, du_total - du_dec, frac


def _fmt_por_dia(bm, v):
    return formatar_valor_unico(v, "moeda") if bm["tipo_real"] == "moeda" else f"{_fmt_pct_1(v)[:-1]} {bm['unidade']}".strip()


def _ident_modelo(papel):
    return (lambda r: f" · {html.escape(str(r['_eq']))}") if papel in ("TRADE", "GERENTE") else (lambda r: "")


def _linha_resultado_modelo(bm, papel, final=False):
    fq = bm["fq"]
    meta, real = bm["meta_tot"], bm["real_tot"]
    if meta <= 0:
        return None
    escopo = {"TRADE": "da empresa", "GERENTE": "da gerência", "SUPERVISOR": "da equipe"}.get(papel, "da equipe")
    pct = real / meta * 100
    rot = "Resultado final" if final else "Resultado"
    txt = f"<strong>{rot} {escopo}:</strong> {fq(real)} de {fq(meta)} (<strong>{_fmt_pct_1(pct)}</strong>)"
    if real >= meta:
        txt += " - meta batida."
    else:
        txt += f"; {'faltaram' if final else 'faltam'} {fq(meta - real)}."
    return txt


def _quebra_necessario_por_grupo(bm, papel, du_dec, du_rest):
    """Sub-itens: quanto cada gerência (Trade) ou equipe (Gerente) precisa por dia útil x o que faz hoje."""
    col_g = {"TRADE": "_ger", "GERENTE": "_eq"}.get(papel)
    cm = bm["com_meta"]
    if not col_g or du_rest <= 0 or cm.empty:
        return ""
    g = cm.groupby(col_g).agg(meta=("_meta", "sum"), real=("_real", "sum"))
    g = g[g["meta"] > 0]
    if len(g) < 2:
        return ""
    g["gap"] = (g["meta"] - g["real"]).clip(lower=0)
    faltam = g[g["gap"] > 0].sort_values("gap", ascending=False)
    bateram = [str(k) for k in g[g["gap"] <= 0].index]
    rot = "gerência" if papel == "TRADE" else "equipe"
    itens = []
    for k, v in faltam.iterrows():
        txt = (f"<strong>{html.escape(str(k))}:</strong> faltam {bm['fq'](v['gap'])} "
               f"({_fmt_pct_1(v['real'] / v['meta'] * 100)} da meta) → precisa de "
               f"{_fmt_por_dia(bm, v['gap'] / du_rest)} por dia útil")
        if du_dec > 0:
            txt += f"; hoje faz {_fmt_por_dia(bm, v['real'] / du_dec)} por dia útil"
        itens.append(txt)
    if bateram:
        itens.append("<strong>Já bateram:</strong> " + ", ".join(html.escape(b) for b in bateram))
    if not itens:
        return ""
    return (f"<br><em>Por {rot} (cada uma pela própria meta):</em><br>"
            + "<br>".join(f"&nbsp;&nbsp;&bull; {i}" for i in itens))


def _fatos_modelo_atencao(pac, papel, bm, data_ref):
    fq, cm, nom = bm["fq"], bm["com_meta"], bm["nomeaveis"]
    ident = _ident_modelo(papel)
    linhas = [l for l in [_linha_resultado_modelo(bm, papel)] if l]
    du_total, du_dec, du_rest, frac = _ritmo_info(data_ref)
    gap_tot = max(bm["meta_tot"] - bm["real_tot"], 0.0)
    if frac > 0 and gap_tot > 0 and bm["meta_tot"] > 0:
        proj = bm["real_tot"] / bm["meta_tot"] * 100 / frac
        if proj < 100:
            txt = f"<strong>Risco:</strong> no ritmo atual, fecha em {_fmt_pct_1(proj)} da meta."
            if du_rest > 0:
                txt += f" Para bater, precisa de {_fmt_por_dia(bm, gap_tot / du_rest)} por dia útil nos {du_rest} dias úteis restantes."
                txt += _quebra_necessario_por_grupo(bm, papel, du_dec, du_rest)
            linhas.append(txt)
    if len(cm) >= 3 and bm["meta_tot"] > 0:
        n_top = min(LIMITE_NOMES_MODELO, len(cm) - 1)
        pesados = nom[nom["_meta"] > 0].nlargest(n_top, "_meta")
        if not pesados.empty:
            soma_p = float(pesados["_meta"].sum()) / bm["meta_tot"] * 100
            itens = "; ".join(
                f"{html.escape(r['_nome'])}{ident(r)}: meta {fq(r['_meta'])} "
                f"({_fmt_pct_1(r['_meta'] / bm['meta_tot'] * 100)} da meta), está em {_fmt_pct_1(r['_pct'])}"
                for _, r in pesados.iterrows()
            )
            linhas.append(
                f"<strong>Maior peso na meta:</strong> {len(pesados)} vendedor(es) somam "
                f"{_fmt_pct_1(soma_p)} da meta - {itens}."
            )
    if not cm.empty:
        mediana = float(cm["_meta"].median())
        sv = nom[(nom["_real"] <= 0) & (nom["_meta"] >= mediana)].sort_values("_meta", ascending=False)
        if not sv.empty:
            itens = ", ".join(f"{html.escape(r['_nome'])}{ident(r)} (meta {fq(r['_meta'])})" for _, r in sv.head(LIMITE_NOMES_MODELO).iterrows())
            extra = f" e mais {len(sv) - LIMITE_NOMES_MODELO}" if len(sv) > LIMITE_NOMES_MODELO else ""
            linhas.append(f"<strong>Sem venda e com meta relevante:</strong> {len(sv)} vendedor(es) - {itens}{extra}.")
        piores = nom[(nom["_real"] > 0) & (nom["_pct"] < 80)].sort_values("_pct").head(LIMITE_NOMES_MODELO)
        if len(cm) > 1 and not piores.empty:
            linhas.append(
                "<strong>Menor % da meta (entre quem já vendeu):</strong> "
                + "; ".join(f"{html.escape(r['_nome'])}{ident(r)}: {_fmt_pct_1(r['_pct'])} (faltam {fq(r['_gap'])})" for _, r in piores.iterrows())
                + "."
            )
        if 0 < frac < 1:
            proj_ind = cm["_pct"] / frac
            abaixo = cm[(proj_ind < 70) & (cm["_pct"] < 100)]
            if not abaixo.empty:
                txt = (f"<strong>Se mantiverem o ritmo atual,</strong> {len(abaixo)} de {len(cm)} vendedor(es) "
                       f"terminam abaixo de 70% da meta")
                col_g = {"TRADE": "_ger", "GERENTE": "_eq"}.get(papel)
                if col_g:
                    cont = abaixo.groupby(col_g).size().sort_values(ascending=False)
                    txt += " (" + " · ".join(f"{html.escape(str(k))} {int(v)}" for k, v in cont.items()) + ")"
                linhas.append(txt + ".")
            col_g = {"TRADE": "_ger", "GERENTE": "_eq"}.get(papel)
            if col_g:
                g = cm.groupby(col_g).agg(meta=("_meta", "sum"), real=("_real", "sum"))
                g = g[g["meta"] > 0]
                g["proj"] = g["real"] / g["meta"] * 100 / frac
                ruins = g[g["proj"] < 100].sort_values("proj")
                if len(g) >= 2 and not ruins.empty:
                    rot = "Gerências" if papel == "TRADE" else "Equipes"
                    linhas.append(
                        f"<strong>{rot} que não batem no ritmo atual:</strong> "
                        + " · ".join(f"{html.escape(str(k))} (projeção {_fmt_pct_1(v['proj'])})" for k, v in ruins.iterrows())
                        + "."
                    )
    if bm["real_tot"] > 0 and len(bm["base"]) > 1:
        top = bm["base"][~bm["base"]["_vago"]].nlargest(1, "_real")
        if not top.empty and float(top["_real"].iloc[0]) / bm["real_tot"] >= 0.5:
            r = top.iloc[0]
            linhas.append(
                f"<strong>Dependência:</strong> {html.escape(r['_nome'])}{ident(r)} responde por "
                f"{_fmt_pct_1(float(r['_real']) / bm['real_tot'] * 100)} do realizado."
            )
    ev = _evolucao_desde_foto(bm, papel, pac.get("titulo", ""), pac.get("data_base"))
    linhas += [ev[k] for k in ("resumo", "travados", "grupos") if ev.get(k)]
    return linhas


def _fatos_modelo_reta_final(pac, papel, bm, data_ref, regras):
    fq, cm, nom = bm["fq"], bm["com_meta"], bm["nomeaveis"]
    ident = _ident_modelo(papel)
    linhas = [l for l in [_linha_resultado_modelo(bm, papel)] if l]
    du_total, du_dec, du_rest, frac = _ritmo_info(data_ref)
    gap_tot = max(bm["meta_tot"] - bm["real_tot"], 0.0)
    if gap_tot > 0 and du_rest > 0:
        txt = f"<strong>Para bater a meta:</strong> {_fmt_por_dia(bm, gap_tot / du_rest)} por dia útil nos {du_rest} dias úteis restantes"
        if du_dec > 0:
            txt += f" (ritmo atual: {_fmt_por_dia(bm, bm['real_tot'] / du_dec)} por dia útil)"
        linhas.append(txt + "." + _quebra_necessario_por_grupo(bm, papel, du_dec, du_rest))
    if not cm.empty:
        perto = nom[(nom["_pct"] >= 80) & (nom["_pct"] < 100)].sort_values("_gap").head(LIMITE_NOMES_MODELO)
        if not perto.empty:
            linhas.append(
                "<strong>Perto da meta (80% a 99%):</strong> "
                + "; ".join(f"{html.escape(r['_nome'])}{ident(r)}: {_fmt_pct_1(r['_pct'])}, faltam {fq(r['_gap'])}" for _, r in perto.iterrows())
                + "."
            )
        bateram = cm[cm["_pct"] >= 100]
        if not bateram.empty:
            linhas.append(f"<strong>Já bateram:</strong> {len(bateram)} de {len(cm)} vendedor(es) com meta.")
        col_g = {"TRADE": "_ger", "GERENTE": "_eq"}.get(papel)
        if col_g:
            g = cm.groupby(col_g).agg(meta=("_meta", "sum"), real=("_real", "sum"))
            g = g[g["meta"] > 0]
            g["pct"] = g["real"] / g["meta"] * 100
            perto_g = g[(g["pct"] >= 80) & (g["pct"] < 100)].sort_values("pct", ascending=False)
            if not perto_g.empty:
                rot = "Gerências" if papel == "TRADE" else "Equipes"
                linhas.append(
                    f"<strong>{rot} perto de bater:</strong> "
                    + " · ".join(f"{html.escape(str(k))} {_fmt_pct_1(v['pct'])} (faltam {fq(v['meta'] - v['real'])})" for k, v in perto_g.iterrows())
                    + "."
                )
    if regras:
        nom_id = nom.assign(_nome=nom["_nome"] + nom.apply(lambda r: ident(r), axis=1)) if not nom.empty else nom
        linhas.extend(_fatos_faixas_mecanica(cm, nom_id, regras, html.escape(pac.get("titulo", "")), fq, bm["tipo_real"]))
    ev = _evolucao_desde_foto(bm, papel, pac.get("titulo", ""), pac.get("data_base"))
    linhas += [ev[k] for k in ("resumo", "aceleraram") if ev.get(k)]
    return linhas


def _fatos_modelo_fechamento(pac, papel, bm, regras):
    fq, cm, nom = bm["fq"], bm["com_meta"], bm["nomeaveis"]
    ident = _ident_modelo(papel)
    linhas = [l for l in [_linha_resultado_modelo(bm, papel, final=True)] if l]
    if not cm.empty:
        bateram = nom[nom["_pct"] >= 100].sort_values("_pct", ascending=False)
        if not bateram.empty:
            nomes = "; ".join(f"{html.escape(r['_nome'])}{ident(r)} ({_fmt_pct_1(r['_pct'])})" for _, r in bateram.head(LIMITE_NOMES_MODELO).iterrows())
            extra = f" e mais {len(bateram) - LIMITE_NOMES_MODELO}" if len(bateram) > LIMITE_NOMES_MODELO else ""
            linhas.append(f"<strong>Bateram a meta:</strong> {len(bateram)} de {len(cm)} - {nomes}{extra}.")
        quase = nom[(nom["_pct"] >= 90) & (nom["_pct"] < 100)].sort_values("_pct", ascending=False).head(LIMITE_NOMES_MODELO)
        if not quase.empty:
            linhas.append(
                "<strong>Ficaram de fora por pouco (90% a 99%):</strong> "
                + "; ".join(f"{html.escape(r['_nome'])}{ident(r)}: {_fmt_pct_1(r['_pct'])} (faltaram {fq(r['_gap'])})" for _, r in quase.iterrows())
                + "."
            )
    # Premiação: quanto foi pago no total (vendedores pela coluna de prêmio; gestores só com valor na planilha)
    col_premio = next((c for c in bm["cols_num"] if "PREMI" in normalizar_texto(c)), None)
    if col_premio:
        base_v = bm["base"]
        premio_v = extrair_serie_numerica(base_v[col_premio]).fillna(0.0)
        tot_v = float(premio_v.sum())
        tot_g, itens_g, gestores = 0.0, [], pd.DataFrame()
        df_c = pac.get("df_completo")
        if df_c is not None and not df_c.empty and col_premio in df_c.columns:
            cats = df_c["CATEGORIA"] if "CATEGORIA" in df_c.columns else pd.Series([""] * len(df_c), index=df_c.index)
            noms = df_c["VENDEDOR"] if "VENDEDOR" in df_c.columns else pd.Series([""] * len(df_c), index=df_c.index)
            papeis = pd.Series([classificar_papel_hierarquico(c, n) for c, n in zip(cats, noms)], index=df_c.index)
            gestores = df_c[papeis.isin(["GERENTE", "SUPERVISOR"])]
            if not gestores.empty:
                premio_g = extrair_serie_numerica(gestores[col_premio]).fillna(0.0)
                tot_g = float(premio_g.sum())
                itens_g = [
                    f"{html.escape(extrair_nome_pessoa_limpo(gestores.at[i, 'VENDEDOR']))} {formatar_valor_unico(float(v), 'moeda')}"
                    for i, v in premio_g.items() if v > 0
                ]
        if tot_v + tot_g > 0:
            sub = []
            if tot_v > 0:
                sub.append(f"<strong>Vendedores:</strong> {formatar_valor_unico(tot_v, 'moeda')} para {int((premio_v > 0).sum())} premiado(s)")
                col_g = {"TRADE": "_ger", "GERENTE": "_eq"}.get(papel)
                if col_g:
                    por_g = premio_v.groupby(base_v[col_g]).agg(["sum", lambda x: int((x > 0).sum())])
                    por_g.columns = ["valor", "qtd"]
                    por_g = por_g[por_g["valor"] > 0].sort_values("valor", ascending=False)
                    if len(por_g) >= 2:
                        rot = "gerência" if papel == "TRADE" else "equipe"
                        sub.append(
                            f"<strong>Por {rot}:</strong> "
                            + " · ".join(f"{html.escape(str(k))} {formatar_valor_unico(float(v['valor']), 'moeda')} ({int(v['qtd'])})" for k, v in por_g.iterrows())
                        )
            if tot_g > 0:
                sub.append(f"<strong>Gestores (valores da planilha):</strong> {formatar_valor_unico(tot_g, 'moeda')} - " + "; ".join(itens_g))
            elif pac.get("premiar_gestores") and not gestores.empty:
                sub.append("<strong>Gestores:</strong> sem valor na planilha - apuração manual")
            nota_gat = (" <em>(valores da planilha: não liberados enquanto a meta Distribuidora não for batida)</em>"
                        if _gatilho_pendente(pac) else "")
            linhas.append(
                f"<strong>Premiação total da campanha:</strong> {formatar_valor_unico(tot_v + tot_g, 'moeda')}{nota_gat}<br>"
                + "<br>".join(f"&nbsp;&nbsp;&bull; {x}" for x in sub)
            )
        elif pac.get("premiar_gestores") and not gestores.empty:
            linhas.append("<strong>Premiação:</strong> nenhum valor de prêmio na planilha até agora - gestores com apuração manual.")
    if regras:
        nom_id = nom.assign(_nome=nom["_nome"] + nom.apply(lambda r: ident(r), axis=1)) if not nom.empty else nom
        linhas.extend(l for l in _fatos_faixas_mecanica(cm, nom_id, regras, html.escape(pac.get("titulo", "")), fq, bm["tipo_real"])
                      if not re.match(r"<strong>Mais perto", l))
    return linhas


# ==============================================================================
# META DISTRIBUIDORA (GATILHO) — aba "Meta Distribuidora" na planilha da campanha
# - Só vale quando a aba existe. Formato: META | REALIZADO (uma linha) ou
#   INDICADOR | META | REALIZADO (uma linha por gatilho).
# - REALIZADO vazio: o portal soma o indicador no ACOMP e avisa para conferir.
# ==============================================================================
def _eh_aba_meta_distribuidora(nome_aba):
    n = re.sub(r"[^A-Z]", "", normalizar_texto(nome_aba))
    return ("DIST" in n and ("META" in n or "GATILHO" in n or "OBJETIVO" in n)) or n.startswith("GATILHO")


_RE_ROT_META = re.compile(r"\b(META|OBJETIVO|ALVO|GATILHO)\b")
_RE_ROT_REAL = re.compile(r"\b(REALIZADO|REALIZ\w*|REAL|ATINGIDO|RESULTADO|ACUMULADO)\b")
# Outros nomes comuns para o realizado (só valem quando a célula não fala em META: "Meta Faturamento" é meta)
_RE_ROT_REAL_SINON = re.compile(r"\b(FATURADO|FATURAMENTO|FAT|VENDIDO|VENDAS?|SELL ?OUT|POSITIVADO|POSITIVACOES|"
                                r"POSITIVACAO|VOLUME|QTD|QUANTIDADE)\b")
_RE_ROT_IND = re.compile(r"\b(INDICADOR|KPI|CRITERIO|TIPO|METRICA)\b")


def _tipo_rotulo_distribuidora(txt):
    """'meta' | 'real' | 'ind' | None para o texto de uma célula (já normalizado)."""
    if not txt or re.search(r"%|PERCENT|GAP|FALTA", txt):
        return None
    if _RE_ROT_REAL.search(txt):
        return "real"
    if _RE_ROT_META.search(txt):
        return "meta"
    if _RE_ROT_IND.search(txt):
        return "ind"
    if _RE_ROT_REAL_SINON.search(txt):
        return "real"
    return None


def _sufixo_rotulo_distribuidora(txt):
    """O que sobra do rótulo (ex.: 'META POSITIVACAO' -> 'POSITIVACAO'), para casar meta e realizado."""
    t = re.sub(r"\b(META|OBJETIVO|ALVO|GATILHO|REALIZADO|REALIZ\w*|REAL|ATINGIDO|RESULTADO|ACUMULADO|"
               r"DISTRIBUIDORA|DIST|DA|DE|DO|TOTAL)\b", " ", txt)
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9 ]", " ", t)).strip()


def _num_celula(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    t = re.sub(r"[R$\s%]", "", str(v).strip().upper())
    if not t or not re.fullmatch(r"-?[\d.,]+", t):
        return None
    if "," in t:  # padrão brasileiro: 1.234,56
        t = t.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3})+", t):  # 2.600 = dois mil e seiscentos
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return None


def _parear_meta_real(metas, reais):
    """metas/reais: listas de (sufixo, valor). Casa pelo sufixo; com 1 de cada, casa direto."""
    pares = []
    usados = set()
    for suf_m, v_m in metas:
        par = next((i for i, (suf_r, _) in enumerate(reais) if i not in usados and suf_r == suf_m), None)
        if par is None and len(metas) == 1 and len(reais) >= 1:
            par = 0
        v_r = None
        suf = suf_m
        if par is not None:
            usados.add(par)
            v_r = reais[par][1]
            suf = suf_m or reais[par][0]  # "Meta | Faturado": o nome do indicador vem do realizado
        pares.append((suf, v_m, v_r))
    return pares


def _ler_meta_distribuidora_excel(caminho_arquivo):
    """Procura meta e realizado na aba, aceitando layouts diferentes:
       - rótulos numa linha e valores embaixo (META | REALIZADO, com ou sem coluna INDICADOR, várias linhas);
       - rótulo e valor lado a lado (Meta: 2600 / Realizado: 1123), inclusive 'Meta Positivação' x 'Realizado Positivação'."""
    try:
        xls = pd.ExcelFile(caminho_arquivo)
        aba = next((s for s in xls.sheet_names if _eh_aba_meta_distribuidora(s)), None)
        if not aba:
            return []
        bruto = pd.read_excel(caminho_arquivo, sheet_name=aba, header=None)
    except Exception:
        return None
    bruto = bruto.iloc[:60, :30]
    norm = bruto.apply(lambda col: col.map(lambda v: normalizar_texto(v) if isinstance(v, str) else ""))
    tipos = norm.apply(lambda col: col.map(_tipo_rotulo_distribuidora))

    # 1) Layout em tabela: linha com rótulo de META e de REALIZADO; valores nas linhas de baixo
    for i in range(len(bruto)):
        linha_t = tipos.iloc[i].tolist()
        cols_meta = [j for j, t in enumerate(linha_t) if t == "meta"]
        cols_real = [j for j, t in enumerate(linha_t) if t == "real"]
        if not cols_meta or not cols_real:
            continue
        col_ind = next((j for j, t in enumerate(linha_t) if t == "ind"), None)
        if col_ind is None:  # coluna sem título à esquerda das metas, com nomes nas linhas de baixo
            col_ind = next((j for j in range(min(cols_meta)) if not norm.iat[i, j]
                            and any(isinstance(bruto.iat[k, j], str) for k in range(i + 1, min(i + 6, len(bruto))))), None)
        suf = {j: _sufixo_rotulo_distribuidora(norm.iat[i, j]) for j in cols_meta + cols_real}
        gatilhos = []
        for k in range(i + 1, len(bruto)):
            metas = [(suf[j], _num_celula(bruto.iat[k, j])) for j in cols_meta]
            metas = [(sf, v) for sf, v in metas if v is not None and v > 0]
            if not metas:
                if gatilhos:
                    break
                continue
            reais = [(suf[j], _num_celula(bruto.iat[k, j])) for j in cols_real]
            ind_lin = str(bruto.iat[k, col_ind]).strip() if col_ind is not None and pd.notna(bruto.iat[k, col_ind]) else ""
            for sf, v_m, v_r in _parear_meta_real(metas, reais):
                gatilhos.append({"indicador": (ind_lin or sf).strip().title() if (ind_lin or sf) else "",
                                 "meta": v_m, "real": v_r, "calculado": False, "aba": aba})
        if gatilhos:
            return gatilhos

    # 2) Layout rótulo -> valor ao lado (ou logo abaixo)
    metas, reais = [], []
    for i in range(len(bruto)):
        for j in range(bruto.shape[1]):
            t = tipos.iat[i, j]
            if t not in ("meta", "real"):
                continue
            valor = None
            for di, dj in ((0, 1), (0, 2), (1, 0)):
                if i + di < len(bruto) and j + dj < bruto.shape[1]:
                    valor = _num_celula(bruto.iat[i + di, j + dj])
                    if valor is not None:
                        break
            if valor is None:
                continue
            (metas if t == "meta" else reais).append((_sufixo_rotulo_distribuidora(norm.iat[i, j]), valor))
    metas = [(sf, v) for sf, v in metas if v > 0]
    if metas:
        return [{"indicador": sf.title(), "meta": v_m, "real": v_r, "calculado": False, "aba": aba}
                for sf, v_m, v_r in _parear_meta_real(metas, reais)]
    return [{"invalido": True, "aba": aba}]


@st.cache_data
def ler_meta_distribuidora(caminho_arquivo, mtime):
    """Lista de gatilhos da aba 'Meta Distribuidora' ([] quando a campanha não tem a aba)."""
    if not caminho_arquivo or not os.path.exists(caminho_arquivo):
        return []
    h, obj = _ler_cache_leitura("meg", caminho_arquivo)
    if obj is not None:
        return obj
    res = _ler_meta_distribuidora_excel(caminho_arquivo)
    if res is None:
        return []
    _gravar_cache_leitura("meg", h, res)
    return res


def _gatilhos_resolvidos(pac, bm=None):
    """Completa o realizado vazio com a soma do indicador (todos os vendedores) e formata os números."""
    saida = []
    for g in pac.get("gatilho") or []:
        if g.get("invalido"):
            continue
        g = dict(g)
        nome_ind = g.get("indicador") or ""
        if bm is not None and (not nome_ind or normalizar_texto(nome_ind) in normalizar_texto(bm.get("nome_ind") or bm["col_real"])):
            fq = bm["fq"]
        elif re.search(r"FAT|R\$|VALOR|VENDA", normalizar_texto(nome_ind)):
            fq = lambda v: formatar_valor_unico(v, "moeda")
        else:
            fq = lambda v: _fmt_num_curto(v)
        if g.get("real") is None:
            if bm is None:
                continue
            df_c = pac.get("df_completo")
            base = df_c if df_c is not None and not df_c.empty else bm["base"]
            g["real"] = float(extrair_serie_numerica(base[bm["col_real"]]).fillna(0.0).sum()) if bm["col_real"] in base.columns else 0.0
            g["calculado"] = True
        g["fq"] = fq
        g["pct"] = g["real"] / g["meta"] * 100 if g["meta"] else 0.0
        g["gap"] = max(g["meta"] - g["real"], 0.0)
        g["batido"] = g["real"] >= g["meta"]
        g["rot"] = f" ({html.escape(nome_ind)})" if nome_ind else ""
        saida.append(g)
    return saida


def _linhas_gatilho(pac, papel, modelo, cfg_ind=None):
    if not pac.get("gatilho"):
        return []
    bm = _base_modelo(pac, cfg_ind)
    linhas = []
    du_total, du_dec, du_rest, frac = _ritmo_info(pac.get("data_base"))
    for g in _gatilhos_resolvidos(pac, bm):
        fq = g["fq"]
        num = f"{fq(g['real'])} de {fq(g['meta'])} ({_fmt_pct_1(g['pct'])})"
        aviso = " <em>(realizado calculado pelo portal - confira)</em>" if g.get("calculado") else ""
        if papel == "VENDEDOR":
            if g["batido"]:
                linhas.append(f"<strong>Meta Distribuidora{g['rot']}:</strong> batida ✅ ({num}). O prêmio desta campanha "
                              f"está liberado por esse critério.{aviso}")
            elif modelo != "fechamento":
                linhas.append(f"<strong>Meta Distribuidora{g['rot']}:</strong> para liberar o prêmio desta campanha, a Distribuidora "
                              f"toda precisa chegar a {fq(g['meta'])}. Hoje está em {fq(g['real'])} "
                              f"({_fmt_pct_1(g['pct'])}); faltam {fq(g['gap'])}.{aviso}")
            continue
        if g["batido"]:
            linhas.append(f"✅ <strong>Meta Distribuidora (gatilho){g['rot']}: batida</strong> - {num}. "
                          f"Prêmios liberados por esse critério.{aviso}")
        elif modelo == "fechamento":
            linhas.append(f"<strong>Meta Distribuidora (gatilho){g['rot']}: não batida</strong> - {num}. "
                          f"Sem o gatilho, os prêmios desta campanha não são liberados.{aviso}")
        else:
            txt = f"<strong>Meta Distribuidora{g['rot']}, gatilho para liberar os prêmios:</strong> {num}; faltam {fq(g['gap'])}"
            if du_rest > 0:
                txt += f", cerca de {fq(g['gap'] / du_rest)} por dia útil nos {du_rest} dias úteis restantes"
            if 0 < frac < 1:
                txt += f". No ritmo atual, fecha em {_fmt_pct_1(g['pct'] / frac)}"
            linhas.append(txt + f". Sem o gatilho, ninguém recebe.{aviso}")
    return linhas


def _gatilho_pendente(pac, cfg_ind=None):
    """Lista dos gatilhos não batidos (já resolvidos/formatados)."""
    if not pac.get("gatilho"):
        return []
    return [g for g in _gatilhos_resolvidos(pac, _base_modelo(pac, cfg_ind)) if not g["batido"]]


# ==============================================================================
# REGRAS DE PREMIAÇÃO (⚙️ seção 5) — blocos combináveis
# Só regra CONFIRMADA (salva na ⚙️) entra nos textos. Texto do vendedor é sempre fórmula (sem IA).
# ==============================================================================
TIPOS_REGRA = {
    "planilha": "Só a planilha (sem regra)",
    "unidade": "Valor por unidade (positivação, caixa, PDV...)",
    "meta": "Bateu a meta, ganha valor fixo",
    "faixas": "Faixas (por % da meta ou por quantidade)",
    "percentual": "% sobre o faturamento",
    "ranking": "Ranking (colocações premiadas)",
    "por_indicador": "Por indicador (cada um paga sua parte)",
}
ROTULO_COLOCACAO = {1: "1º lugar", 2: "2º lugar", 3: "3º lugar"}


def _regra_padrao():
    return {"tipo": "planilha", "indicador": "", "valor": 0.0, "degrau": 1, "teto": 0.0,
            "gatilho_min": 0.0, "gatilho_col": "", "extra_pct": 0.0, "extra_valor": 0.0,
            "faixas": [], "faixas_base": "pct_meta", "faixas_modo": "fixo",
            "percentual": 0.0, "col_fat": "", "ranking_n": 3, "ranking_premios": [], "ranking_minimo": 0.0,
            "valor_supervisor": 0.0, "valor_gerente": 0.0, "cond_gestores": "",
            "kpis": [],  # por_indicador: [{"nome", "modo": meta|unidade, "meta", "real", "valor", "minimo_pct", "degrau", "teto"}]
            "ranking_grupo": "",  # ranking separado por "GERENCIA" ou "EQUIPE" ("" = geral)
            "status": "sem", "origem": "", "prova": ""}


def _normalizar_regra(r):
    base = _regra_padrao()
    if isinstance(r, dict):
        base.update({k: v for k, v in r.items() if k in base})
    if base["tipo"] not in TIPOS_REGRA:
        base["tipo"] = "planilha"
    base["cond_gestores"] = str(base.get("cond_gestores") or "")[:200]
    kpis = []
    for kp in (base.get("kpis") or [])[:3]:
        if not isinstance(kp, dict) or not kp.get("real"):
            continue
        modo_k = kp.get("modo") if kp.get("modo") in ("meta", "unidade") else "meta"
        if modo_k == "meta" and (not kp.get("meta") or kp.get("meta") == kp.get("real")):
            continue
        try:
            valor_k, min_k = float(kp.get("valor") or 0), float(kp.get("minimo_pct") or 100)
            deg_k, teto_k = max(1, int(float(kp.get("degrau") or 1))), float(kp.get("teto") or 0)
        except (TypeError, ValueError):
            valor_k, min_k, deg_k, teto_k = 0.0, 100.0, 1, 0.0
        kpis.append({"nome": str(kp.get("nome") or kp["real"]).strip()[:40], "modo": modo_k,
                     "meta": str(kp.get("meta") or "") if modo_k == "meta" else "", "real": str(kp["real"]),
                     "valor": valor_k, "minimo_pct": min_k if min_k > 0 else 100.0, "degrau": deg_k, "teto": teto_k})
    base["kpis"] = kpis
    base["ranking_grupo"] = base.get("ranking_grupo") if base.get("ranking_grupo") in ("GERENCIA", "EQUIPE") else ""
    for k in ("valor", "teto", "gatilho_min", "extra_pct", "extra_valor", "percentual", "ranking_minimo",
              "valor_supervisor", "valor_gerente"):
        try:
            base[k] = float(base[k] or 0)
        except (TypeError, ValueError):
            base[k] = 0.0
    try:
        base["degrau"] = max(1, int(base["degrau"] or 1))
        base["ranking_n"] = max(1, int(base["ranking_n"] or 1))
    except (TypeError, ValueError):
        base["degrau"], base["ranking_n"] = 1, 3
    col_g = str(base.get("gatilho_col") or base.get("indicador") or "")
    if base["tipo"] == "meta" and base["gatilho_min"] >= 99 and ("%" in col_g or "PERCENT" in col_g.upper()):
        base["gatilho_min"], base["gatilho_col"] = 0.0, ""  # "bateu a meta" já exige 100%: mínimo repetido
    base["faixas"] = sorted([{"min": float(f["min"]), "valor": float(f["valor"])} for f in (base["faixas"] or [])
                             if isinstance(f, dict) and "min" in f and "valor" in f], key=lambda f: f["min"])
    base["ranking_premios"] = [float(x) for x in (base["ranking_premios"] or []) if str(x).strip() != ""]
    return base


def _regra_ativa(regra):
    return bool(regra) and regra.get("status") == "confirmada" and regra.get("tipo") != "planilha"


def _cfg_campanha_simples(nome_campanha):
    """Config salva (ou herdada) da campanha, normalizada, sem depender da lista de gerências do banco."""
    try:
        camps = _carregar_config_campanhas()["campanhas"]
        cfg = camps.get(nome_campanha)
        if not isinstance(cfg, dict):
            cfg = _herdar_config(nome_campanha, dict(camps))
        return _normalizar_config(cfg or {})
    except Exception:
        return _normalizar_config({})


def _base_ranking_campanha(nome_campanha, df_enr_completo):
    """Todos os vendedores da campanha no recorte da ⚙️ (para ranking/pódio)."""
    try:
        return filtrar_base_para_totais(_recorte_config_df(df_enr_completo, _cfg_campanha_simples(nome_campanha)),
                                        apenas_vendedores=True)
    except Exception:
        return None


def _obter_regra_campanha(nome_campanha):
    try:
        camps = _carregar_config_campanhas()["campanhas"]
        cfg = camps.get(nome_campanha)
        if not isinstance(cfg, dict):
            cfg = _herdar_config(nome_campanha, dict(camps))
        return _normalizar_regra((cfg or {}).get("regra"))
    except Exception:
        return _regra_padrao()


def _parse_lista_valores(txt):
    """'250; 150; 100' -> [250.0, 150.0, 100.0] (aceita 1.000,50)."""
    out = []
    for p in re.split(r"[;\n]+", str(txt or "")):
        v = _num_celula(p.strip()) if p.strip() else None
        if v is not None:
            out.append(v)
    return out


def _parse_faixas(txt):
    """'85=100; 90=200; 100=300' -> [{'min':85,'valor':100}, ...]."""
    out = []
    for p in re.split(r"[;\n]+", str(txt or "")):
        if "=" not in p:
            continue
        a, b = p.split("=", 1)
        va, vb = _num_celula(a.strip().rstrip("%")), _num_celula(b.strip())
        if va is not None and vb is not None:
            out.append({"min": va, "valor": vb})
    return sorted(out, key=lambda f: f["min"])


def _fmt_rs(v):
    return formatar_valor_unico(float(v), "moeda")


def _fmt_q(v):
    return _fmt_num_curto(float(v))


def _col_indicador_regra(regra, df, cols_num, bm=None):
    c = regra.get("indicador")
    if c and c in df.columns:
        return c
    if regra.get("tipo") == "percentual":
        return _col_fat_regra(regra, df, cols_num)
    if bm and bm.get("col_real") in df.columns:
        return bm["col_real"]
    col_p = _col_premio_vendedor(cols_num)
    cand = [x for x in cols_num if x != col_p and not re.search(r"%|PERCENT|GAP|META|RANK", normalizar_texto(x))]
    return cand[0] if cand else None


def _col_fat_regra(regra, df, cols_num):
    c = regra.get("col_fat")
    if c and c in df.columns:
        return c
    return next((x for x in cols_num if re.search(r"FATUR|VENDA|VALOR|R\$", normalizar_texto(x))
                 and "META" not in normalizar_texto(x) and "%" not in str(x)), None)


def _valor_col(row, col):
    if not col or col not in row:
        return 0.0
    v = extrair_serie_numerica(pd.Series([row[col]])).iloc[0]
    return 0.0 if pd.isna(v) else float(v)


def _eh_col_percentual(col):
    n = normalizar_texto(col or "")
    return "%" in str(col or "") or "PERCENT" in n or "ATINGIMENTO" in n


def _valor_gatilho(row, col, minimo):
    """Valor comparado com o mínimo da regra. Coluna de % guardada como fração (1,1 = 110%) com mínimo
    escrito em % (100) é convertida, senão ninguém passaria do mínimo."""
    v = _valor_col(row, col)
    if _eh_col_percentual(col) and minimo > 10 and abs(v) <= 10:
        v *= 100
    return v


def _status_kpi(kp, row):
    """(meta, realizado, pct, bateu) de um indicador da regra 'por indicador' numa linha.
    Modo 'unidade': meta = 1 (participa), pct = None, bateu = já ganha alguma coisa."""
    r = _valor_col(row, kp["real"])
    if kp.get("modo") == "unidade":
        return 1.0, r, None, _premio_kpi(kp, row) > 0
    m = _valor_col(row, kp["meta"])
    pct = r / m * 100 if m > 0 else None
    return m, r, pct, pct is not None and pct >= kp.get("minimo_pct", 100)


def _premio_kpi(kp, row):
    r = _valor_col(row, kp["real"])
    if kp.get("modo") == "unidade":
        v = int(r // kp.get("degrau", 1)) * kp["valor"]
        return min(v, kp["teto"]) if kp.get("teto") else v
    m = _valor_col(row, kp["meta"])
    return kp["valor"] if m > 0 and r / m * 100 >= kp.get("minimo_pct", 100) else 0.0


def _kpis_batidos(regra, row):
    return [kp for kp in regra.get("kpis") or [] if _status_kpi(kp, row)[3]]


def premio_pela_regra(regra, row, ctx):
    """Prêmio calculado pela regra para uma linha. ctx: col_ind, col_gat, col_fat, pct_meta (ou None)."""
    q = _valor_col(row, ctx.get("col_ind"))
    gat_q = _valor_gatilho(row, ctx.get("col_gat") or ctx.get("col_ind"), regra["gatilho_min"])
    if regra["gatilho_min"] and gat_q < regra["gatilho_min"]:
        return 0.0
    t = regra["tipo"]
    if t == "por_indicador":
        return sum(_premio_kpi(kp, row) for kp in regra.get("kpis") or [])
    if t == "unidade":
        passos = int(q // regra["degrau"]) if regra["degrau"] > 1 else q
        v = passos * regra["valor"]
        return min(v, regra["teto"]) if regra["teto"] else v
    if t == "percentual":
        return _valor_col(row, ctx.get("col_fat")) * regra["percentual"] / 100
    pct = ctx.get("pct_meta")
    if t == "meta":
        if pct is None or pct < 100:
            return 0.0
        extra = int((pct - 100) // regra["extra_pct"]) * regra["extra_valor"] if regra["extra_pct"] else 0.0
        return regra["valor"] + extra
    if t == "faixas":
        base = pct if regra["faixas_base"] == "pct_meta" else q
        if base is None:
            return 0.0
        faixa = None
        for f in regra["faixas"]:
            if base >= f["min"]:
                faixa = f
        if not faixa:
            return 0.0
        return faixa["valor"] * q if regra["faixas_modo"] == "por_unidade" else faixa["valor"]
    return 0.0


def _ranking(df_rank, regra, col_ind):
    """DataFrame com _nome, _q, _pos (empate = mesma posição), só quem participa (>= mínimo)."""
    if df_rank is None or df_rank.empty or not col_ind or col_ind not in df_rank.columns:
        return pd.DataFrame(columns=["_nome", "_cod", "_q", "_pos", "_eq"])
    d = pd.DataFrame({
        "_nome": df_rank["VENDEDOR"].map(extrair_nome_pessoa_limpo) if "VENDEDOR" in df_rank.columns else "",
        "_cod": df_rank["COD"].astype(str).str.strip() if "COD" in df_rank.columns else "",
        "_eq": df_rank["EQUIPE"].fillna("").astype(str) if "EQUIPE" in df_rank.columns else "",
        "_q": extrair_serie_numerica(df_rank[col_ind]).fillna(0.0),
    })
    grp = (regra or {}).get("ranking_grupo") or ""
    d["_grp"] = (df_rank[grp].fillna("").astype(str).str.strip() if grp and grp in df_rank.columns else "")
    d = d[d["_q"] > 0].sort_values("_q", ascending=False)
    if d.empty:
        d["_pos"] = pd.Series(dtype=int)
        return d
    d["_pos"] = d.groupby("_grp")["_q"].rank(method="min", ascending=False).astype(int)  # cada grupo tem seu pódio
    return d


def _ctx_regra(regra, df, cols_num, bm=None):
    return {"col_ind": _col_indicador_regra(regra, df, cols_num, bm),
            "col_gat": regra.get("gatilho_col") if regra.get("gatilho_col") in df.columns else None,
            "col_fat": _col_fat_regra(regra, df, cols_num)}


def _pct_meta_linha(row, bm):
    if not bm:
        return None
    m, r = _valor_col(row, bm["col_meta"]), _valor_col(row, bm["col_real"])
    return r / m * 100 if m > 0 else None


def _linhas_regra_vendedor(pac, regra, modelo):
    df_v = pac.get("df_bruto_vendedores")
    if df_v is None or df_v.empty:
        return []
    row = df_v.iloc[0]
    cols_num = pac.get("cols_num", [])
    bm = _base_modelo(pac, None)
    ctx = _ctx_regra(regra, df_v, cols_num, bm)
    ctx["pct_meta"] = _pct_meta_linha(row, bm)
    q = _valor_col(row, ctx["col_ind"])
    rot_ind = (ctx["col_ind"] or "").strip().lower()
    col_p = _col_premio_vendedor(cols_num)
    premio_plan = _valor_col(row, col_p) if col_p else None
    premio = premio_plan if premio_plan is not None and col_p else premio_pela_regra(regra, row, ctx)
    gat_pend = bool(_gatilho_pendente(pac))
    if modelo == "fechamento" and gat_pend:
        return []  # a mensagem de "não premiou pelo gatilho" já cobre
    sufixo = " (depende da meta Distribuidora)" if gat_pend else ""
    verbo = "Ganhou" if modelo == "fechamento" else "Já ganhou"
    linhas = []
    t = regra["tipo"]
    gq = _valor_gatilho(row, ctx["col_gat"] or ctx["col_ind"], regra["gatilho_min"])
    if regra["gatilho_min"] and gq < regra["gatilho_min"] and t != "ranking":
        falta = regra["gatilho_min"] - gq
        linhas.append(f"<strong>Ainda não está premiando:</strong> o prêmio libera com {_fmt_q(regra['gatilho_min'])} "
                      f"de {html.escape(ctx['col_gat'] or rot_ind)}. Você tem {_fmt_q(gq)}"
                      + (f"; faltam {_fmt_q(falta)}." if modelo != "fechamento" else "."))
        return linhas
    if t == "unidade":
        txt = f"<strong>{verbo}:</strong> {_fmt_rs(premio)}{sufixo} com {_fmt_q(q)} ({html.escape(rot_ind)})."
        if modelo != "fechamento":
            if regra["teto"] and premio >= regra["teto"]:
                txt += f" Você já chegou ao teto de {_fmt_rs(regra['teto'])}."
            elif regra["degrau"] > 1:
                prox = (int(q // regra["degrau"]) + 1) * regra["degrau"]
                txt += f" Faltam {_fmt_q(prox - q)} para o próximo prêmio de {_fmt_rs(regra['valor'])}."
            else:
                txt += f" Cada uma a mais vale {_fmt_rs(regra['valor'])}."
                if regra["teto"]:
                    txt += f" Teto: {_fmt_rs(regra['teto'])}."
        linhas.append(txt)
    elif t == "percentual":
        linhas.append(f"<strong>{verbo}:</strong> {_fmt_rs(premio)}{sufixo} "
                      f"({_fmt_pct_1(regra['percentual'])[:-1]}% sobre o faturamento).")
    elif t == "meta":
        if ctx["pct_meta"] is not None and ctx["pct_meta"] >= 100:
            linhas.append(f"<strong>{verbo}:</strong> {_fmt_rs(premio)}{sufixo} por bater a meta.")
            if regra["extra_pct"] and modelo != "fechamento":
                prox = (int((ctx["pct_meta"] - 100) // regra["extra_pct"]) + 1) * regra["extra_pct"] + 100
                linhas.append(f"Ao chegar em {_fmt_pct_1(prox)} da meta, ganha mais {_fmt_rs(regra['extra_valor'])}.")
        elif modelo != "fechamento":
            linhas.append(f"<strong>Prêmio ao bater a meta:</strong> {_fmt_rs(regra['valor'])}{sufixo}.")
    elif t == "faixas" and regra["faixas"]:
        base = ctx["pct_meta"] if regra["faixas_base"] == "pct_meta" else q
        unid = "% da meta" if regra["faixas_base"] == "pct_meta" else f" de {rot_ind}"
        atual = None
        for f in regra["faixas"]:
            if base is not None and base >= f["min"]:
                atual = f
        prox = next((f for f in regra["faixas"] if base is None or base < f["min"]), None)
        if atual:
            linhas.append(f"<strong>{verbo}:</strong> {_fmt_rs(premio)}{sufixo} (faixa a partir de "
                          f"{_fmt_q(atual['min'])}{unid}).")
        if prox and modelo != "fechamento" and base is not None:
            linhas.append(f"<strong>Próxima faixa:</strong> {_fmt_q(prox['min'])}{unid} "
                          f"(faltam {_fmt_q(prox['min'] - base)}{'' if regra['faixas_base'] == 'pct_meta' else ''}) "
                          f"→ {_fmt_rs(prox['valor'] * (q if regra['faixas_modo'] == 'por_unidade' else 1))}.")
        if not atual and not prox:
            linhas.append("Sem faixa atingida.")
    elif t == "ranking":
        linhas += _linhas_ranking_vendedor(pac, regra, ctx, row, modelo, sufixo)
    elif t == "por_indicador" and regra["kpis"]:
        premio_r = premio_pela_regra(regra, row, ctx)
        bm_pr = _base_modelo(pac, pac.get("_cfg_ind"))
        col_princ = bm_pr["col_real"] if bm_pr else None
        partes = []
        for kp in regra["kpis"]:
            m, r, pct, bateu = _status_kpi(kp, row)
            if m <= 0:
                continue
            if kp.get("modo") == "unidade":
                fq_u = lambda v, c=kp["real"]: _fmt_qtd(v, "int", _rotulo_unidade(c))
                pr_k = _premio_kpi(kp, row)
                txt_k = f"<strong>{html.escape(kp['nome'])}:</strong> {fq_u(r)}"
                txt_k += f" → {_fmt_rs(pr_k)}{sufixo}." if pr_k > 0 else " (ainda sem prêmio)."
                if modelo != "fechamento":
                    if kp["teto"] and pr_k >= kp["teto"]:
                        txt_k += f" Já chegou ao teto de {_fmt_rs(kp['teto'])}."
                    else:
                        prox = (int(r // kp["degrau"]) + 1) * kp["degrau"]
                        txt_k += f" Faltam {fq_u(prox - r)} para mais {_fmt_rs(kp['valor'])}."
                partes.append(txt_k)
                continue
            if kp["real"] == col_princ:  # números já estão na linha do indicador principal
                partes.append(f"<strong>{html.escape(kp['nome'])}:</strong> "
                              + (f"meta batida, garante {_fmt_rs(kp['valor'])}{sufixo}." if bateu else
                                 ("não bateu." if modelo == "fechamento" else f"ao bater a meta, garante {_fmt_rs(kp['valor'])}.")))
                continue
            fq_k = lambda v, c=kp["real"]: _fmt_qtd(v, tipo_coluna(c, df_v[c]) if c in df_v.columns else "int", _rotulo_unidade(c))
            alvo = m * kp["minimo_pct"] / 100
            if bateu:
                partes.append(f"<strong>{html.escape(kp['nome'])}:</strong> meta batida ({fq_k(r)} de {fq_k(m)}), "
                              f"garante {_fmt_rs(kp['valor'])}{sufixo}.")
            elif modelo == "fechamento":
                partes.append(f"<strong>{html.escape(kp['nome'])}:</strong> {fq_k(r)} de {fq_k(m)} "
                              f"({_fmt_pct_1(pct or 0)}), não bateu.")
            else:
                partes.append(f"<strong>{html.escape(kp['nome'])}:</strong> {fq_k(r)} de {fq_k(m)} "
                              f"({_fmt_pct_1(pct or 0)}); faltam {fq_k(max(alvo - r, 0))} para garantir {_fmt_rs(kp['valor'])}.")
        linhas += partes
        if partes and (premio_r > 0 or modelo == "fechamento"):
            linhas.append(f"<strong>{verbo} pela regra:</strong> {_fmt_rs(premio_r)}{sufixo}." if premio_r > 0
                          else "<strong>Não premiou</strong> nesta campanha.")
    return linhas


def _premio_colocacao(regra, pos):
    p = regra["ranking_premios"]
    return p[pos - 1] if 1 <= pos <= len(p) else None


def _linhas_ranking_vendedor(pac, regra, ctx, row, modelo, sufixo):
    rk = _ranking(pac.get("df_ranking"), regra, ctx["col_ind"])
    n = regra["ranking_n"]
    rot = (ctx["col_ind"] or "").strip().lower()
    q = _valor_col(row, ctx["col_ind"])
    minimo = regra["ranking_minimo"]
    rot_pod = "o 1º lugar ganha" if n == 1 else f"os {n} primeiros ganham"
    grp = regra.get("ranking_grupo") or ""
    if grp and not rk.empty:  # ranking separado: compara só com o grupo do vendedor
        meu_grp = str(row.get(grp, "") or "").strip()
        rk = rk[rk["_grp"] == meu_grp]
        rot_pod += " da sua " + ("gerência" if grp == "GERENCIA" else "equipe")
    if rk.empty:
        return [f"<strong>Ranking:</strong> só {rot_pod}. Ainda não há resultado lançado."]
    cod = str(row.get("COD", "")).strip()
    eu = rk[rk["_cod"] == cod]
    pos = int(eu["_pos"].iloc[0]) if not eu.empty else None
    elegiveis = rk[rk["_q"] >= minimo] if minimo else rk
    corte = elegiveis[elegiveis["_pos"] <= n]["_q"].min() if (elegiveis["_pos"] <= n).any() else None
    if minimo and len(elegiveis) < n:
        corte = None  # ainda sobra vaga no pódio: basta chegar ao mínimo
    linhas = []
    if minimo and q < minimo:
        if modelo == "fechamento":
            return [f"<strong>Terminou com {_fmt_q(q)} ({html.escape(rot)})</strong> (não concorreu: o mínimo para "
                    f"concorrer era {_fmt_q(minimo)})."]
        linhas.append(f"<strong>Você tem {_fmt_q(q)} ({html.escape(rot)})</strong> (ainda não está concorrendo: "
                      f"o prêmio habilita com {_fmt_q(minimo)}; faltam {_fmt_q(minimo - q)}).")
        if corte is not None:
            linhas.append(f"Hoje, para entrar no pódio ({n}º lugar) é preciso {_fmt_q(corte)}.")
        else:
            linhas.append(f"O pódio ainda tem vaga: quem chegar a {_fmt_q(minimo)} já entra.")
        return linhas
    if pos is None:
        linhas.append(f"<strong>Você ainda não pontuou</strong> (não está ganhando: só {rot_pod}"
                      + (f"; hoje o {n}º lugar tem {_fmt_q(corte)})." if corte is not None else ")."))
        return linhas
    empatados = int((rk["_pos"] == pos).sum())
    txt_pos = f"{pos}º" + (" (empatado)" if empatados > 1 else "")
    if pos <= n:
        premio = _premio_colocacao(regra, pos)
        verbo = "Terminou" if modelo == "fechamento" else "Você está"
        txt = f"<strong>{verbo} em {txt_pos} com {_fmt_q(q)} ({html.escape(rot)})</strong>"
        txt += f" (prêmio de {_fmt_rs(premio)}{sufixo})." if premio else "."
        linhas.append(txt)
        if modelo != "fechamento":
            if pos > 1:
                acima = rk[rk["_pos"] < pos]["_q"].min()
                linhas.append(f"Para subir uma posição faltam {_fmt_q(acima - q + 1)}.")
            abaixo = rk[rk["_pos"] > n]["_q"].max() if (rk["_pos"] > n).any() else None
            if abaixo is not None:
                linhas.append(f"O primeiro fora do pódio está a {_fmt_q(q - abaixo)} de você.")
    else:
        verbo = "Terminou" if modelo == "fechamento" else "Você está"
        txt = f"<strong>{verbo} em {txt_pos} com {_fmt_q(q)} ({html.escape(rot)})</strong> (não está ganhando: só {rot_pod}"
        if modelo == "fechamento":
            txt += f"; o pódio fechou em {_fmt_q(corte)})." if corte is not None else ")."
        else:
            premio_n = _premio_colocacao(regra, n)
            txt += (f"; para chegar ao {n}º lugar, hoje com {_fmt_q(corte)}, faltam {_fmt_q(corte - q + 1)}"
                    + (f", e o {n}º lugar paga {_fmt_rs(premio_n)}" if premio_n else "") + ").")
        linhas.append(txt)
    return linhas


def _linhas_regra_gestor(pac, regra, papel, modelo):
    df_v = pac.get("df_bruto_vendedores")
    if df_v is None or df_v.empty:
        return []
    cols_num = pac.get("cols_num", [])
    bm = _base_modelo(pac, None)
    ctx = _ctx_regra(regra, df_v, cols_num, bm)
    rot = (ctx["col_ind"] or "").strip().lower()
    linhas = []
    gat_pend = bool(_gatilho_pendente(pac))
    sufixo = " (só libera com a meta Distribuidora)" if gat_pend else ""
    if regra["tipo"] == "ranking":
        rk = _ranking(pac.get("df_ranking"), regra, ctx["col_ind"])
        n = regra["ranking_n"]
        if rk.empty:
            return [f"<strong>Ranking ({n} premiado(s)):</strong> ainda sem resultado lançado."]
        rk = rk[rk["_q"] >= regra["ranking_minimo"]] if regra["ranking_minimo"] else rk
        grp = regra.get("ranking_grupo") or ""
        if grp:  # um pódio por gerência/equipe (só os grupos desta visão)
            meus = set(df_v[grp].fillna("").astype(str).str.strip()) if grp in df_v.columns else set()
            blocos = []
            for g in sorted(x for x in rk["_grp"].unique() if not meus or x in meus):
                pod_g = rk[(rk["_grp"] == g) & (rk["_pos"] <= n)]
                itens_g = " · ".join(f"{p}º {html.escape(nm)} ({_fmt_q(qv)})" for nm, qv, p in
                                     zip(pod_g["_nome"], pod_g["_q"], pod_g["_pos"]))
                blocos.append(f"&nbsp;&nbsp;&bull; <strong>{html.escape(g or 'Sem grupo')}:</strong> {itens_g or 'ninguém habilitado'}")
            rot_g = "gerência" if grp == "GERENCIA" else "equipe"
            return [f"<strong>Pódio hoje por {rot_g} ({n} premiado(s) em cada, por {html.escape(rot)}"
                    + (f", mínimo {_fmt_q(regra['ranking_minimo'])}" if regra["ranking_minimo"] else "") + f"){sufixo}:</strong><br>"
                    + ("<br>".join(blocos) if blocos else "&nbsp;&nbsp;ninguém habilitado ainda")]
        pod = rk[rk["_pos"] <= n]
        itens = " · ".join(f"{p}º {html.escape(nm)} ({_fmt_q(qv)})" + (f" {_fmt_rs(_premio_colocacao(regra, p))}"
                           if _premio_colocacao(regra, p) else "") for nm, qv, p in zip(pod["_nome"], pod["_q"], pod["_pos"]))
        linhas.append(f"<strong>Pódio hoje ({n} premiado(s), por {html.escape(rot)}):</strong> {itens or 'ninguém habilitado'}{sufixo}.")
        fora = rk[rk["_pos"] > n].head(3)
        if not fora.empty and not pod.empty and modelo != "fechamento":
            corte = pod["_q"].min()
            linhas.append("<strong>Perto de entrar:</strong> " + " · ".join(
                f"{html.escape(nm)} a {_fmt_q(corte - qv + 1)}" for nm, qv in zip(fora["_nome"], fora["_q"])) + ".")
        return linhas
    if regra["tipo"] == "por_indicador" and regra["kpis"]:
        stats = [[_status_kpi(kp, row) for kp in regra["kpis"]] for _, row in df_v.iterrows()]
        com_meta_k = [sum(1 for st_l in stats if st_l[i][0] > 0) for i in range(len(regra["kpis"]))]
        bat_k = [sum(1 for st_l in stats if st_l[i][3]) for i in range(len(regra["kpis"]))]
        todos = sum(1 for st_l in stats if all(x[3] for x in st_l if x[0] > 0) and any(x[0] > 0 for x in st_l))
        linhas.append("<strong>Por indicador:</strong> " + " · ".join(
            (f"{html.escape(kp['nome'])}: {b} vendedor(es) já pagando" if kp.get("modo") == "unidade"
             else f"{html.escape(kp['nome'])} {b} de {n} bateram")
            for kp, b, n in zip(regra["kpis"], bat_k, com_meta_k))
            + (f" · {todos} bateram todos" if len(regra["kpis"]) > 1 and all(kp.get("modo") != "unidade" for kp in regra["kpis"])
               else "") + f"{sufixo}.")
    col_p = _col_premio_vendedor(cols_num)
    pres = []
    for _, row in df_v.iterrows():
        c = dict(ctx, pct_meta=_pct_meta_linha(row, bm))
        pres.append(premio_pela_regra(regra, row, c))
    serie_regra = pd.Series(pres, index=df_v.index)
    tot_regra = float(serie_regra.sum())
    n_ganhando = int((serie_regra > 0).sum())
    txt = (f"<strong>Premiação pela regra:</strong> {_fmt_rs(tot_regra)} para {n_ganhando} de {len(df_v)} "
           f"vendedor(es){sufixo}.")
    if col_p and col_p in df_v.columns:
        plan = extrair_serie_numerica(df_v[col_p]).fillna(0.0)
        tot_plan = float(plan.sum())
        dif = int(((plan - serie_regra).abs() > 0.01).sum())
        if dif:
            txt += f" ⚠️ Na planilha: {_fmt_rs(tot_plan)}; {dif} vendedor(es) com prêmio diferente da regra (confira)."
        else:
            txt += " Confere com a planilha."
    if papel == "TRADE":  # total pela regra e conferência com a planilha: só na Visão Trade (nunca para gestores)
        linhas.append(txt)
    # Coluna de oportunidade da planilha (ex.: "PDVS PERTO DO DOBRO (5 A 9 CX)"): quem está perto do próximo prêmio
    col_perto = next((c for c in cols_num if "PERTO" in normalizar_texto(c) and c in df_v.columns), None)
    if col_perto and modelo != "fechamento":
        q_p = extrair_serie_numerica(df_v[col_perto]).fillna(0.0)
        com = q_p[q_p > 0].sort_values(ascending=False)
        if len(com):
            nomes = "; ".join(f"{html.escape(extrair_nome_pessoa_limpo(df_v.at[i, 'VENDEDOR']))} ({_fmt_q(v)})"
                              for i, v in com.head(LIMITE_NOMES_MODELO).items() if "VENDEDOR" in df_v.columns)
            extra = f" e mais {len(com) - LIMITE_NOMES_MODELO}" if len(com) > LIMITE_NOMES_MODELO else ""
            linhas.append(f"<strong>Perto do próximo prêmio ({html.escape(str(col_perto).lower())}):</strong> "
                          f"{_fmt_q(float(com.sum()))} em {len(com)} vendedor(es) - {nomes}{extra}.")
    if papel == "TRADE" and regra["tipo"] in ("unidade", "percentual") and modelo != "fechamento":
        _, _, _, frac = _ritmo_info(pac.get("data_base"))
        if 0 < frac < 1 and tot_regra > 0:
            proj = tot_regra / frac
            if regra["tipo"] == "unidade" and regra["teto"]:
                proj = min(proj, regra["teto"] * len(df_v))
            linhas.append(f"<strong>No ritmo atual,</strong> a premiação termina perto de {_fmt_rs(proj)}.")
    if regra["gatilho_min"]:
        gq = extrair_serie_numerica(df_v[ctx["col_gat"] or ctx["col_ind"]]).fillna(0.0) if (ctx["col_gat"] or ctx["col_ind"]) else None
        if gq is not None:
            perto = int(((gq < regra["gatilho_min"]) & (gq >= regra["gatilho_min"] * 0.7)).sum())
            if perto:
                linhas.append(f"<strong>Perto de liberar o prêmio:</strong> {perto} vendedor(es) a menos de 30% do "
                              f"mínimo de {_fmt_q(regra['gatilho_min'])}.")
    return linhas


def linhas_regra_premiacao(pac, papel, modelo):
    regra = pac.get("regra")
    if not _regra_ativa(regra):
        return []
    try:
        if papel == "VENDEDOR":
            return _linhas_regra_vendedor(pac, regra, modelo)
        return _linhas_regra_gestor(pac, regra, papel, modelo)
    except Exception:
        return []


# ---------------- Dedução da regra pelos dados ----------------
def deduzir_regra(df_vend, cols_num, bm=None):
    """Testa padrões simples entre o prêmio e as outras colunas. Devolve (regra, prova) ou (None, motivo)."""
    col_p = _col_premio_vendedor(cols_num)
    if not col_p or df_vend is None or df_vend.empty:
        return None, "sem coluna de prêmio na planilha"
    p = extrair_serie_numerica(df_vend[col_p]).fillna(0.0)
    if (p > 0).sum() < 3:
        return None, "poucos vendedores com prêmio para deduzir (precisa de pelo menos 3)"
    cand = [c for c in cols_num if c != col_p and not re.search(r"%|PERCENT|GAP|RANK|CUPO", normalizar_texto(c))]
    melhor = None
    # Bateu a meta -> valor fixo
    if bm and bm.get("col_meta") in df_vend.columns:
        m = extrair_serie_numerica(df_vend[bm["col_meta"]]).fillna(0.0)
        r = extrair_serie_numerica(df_vend[bm["col_real"]]).fillna(0.0)
        ok = m > 0
        bateu = (r >= m) & ok
        if bateu.sum() >= 2 and ok.sum() >= 3:
            vals = p[bateu]
            if (p[ok & ~bateu] <= 0).all() and vals.nunique() == 1 and vals.iloc[0] > 0:
                regra = dict(_regra_padrao(), tipo="meta", valor=float(vals.iloc[0]), indicador=bm["col_real"])
                return regra, f"prêmio de {_fmt_rs(vals.iloc[0])} só para quem bateu a meta: confere em {int(ok.sum())} de {int(ok.sum())} vendedores com meta"
    for c in cand:
        x = extrair_serie_numerica(df_vend[c]).fillna(0.0)
        base = x > 0
        if base.sum() < 3:
            continue
        com = base & (p > 0)
        if com.sum() < 3:
            continue
        razao = (p[com] / x[com])
        med = float(razao.median())
        if med <= 0:
            continue
        # Linear (por unidade ou % do faturamento), com mínimo opcional
        acerto = (abs(p[com] - x[com] * med) <= max(0.01, med * 0.01)).sum()
        sem = base & (p <= 0)
        minimo = float(x[com].min()) if sem.any() else 0.0
        if sem.any() and (x[sem] >= minimo).any():
            minimo = None  # há gente acima do "mínimo" sem prêmio: não é linear com mínimo
        if minimo is not None and acerto >= 0.95 * com.sum():
            eh_fat = tipo_coluna(c, df_vend[c]) == "moeda" or re.search(r"FATUR|VENDA|VALOR", normalizar_texto(c))
            if eh_fat:
                regra = dict(_regra_padrao(), tipo="percentual", percentual=round(med * 100, 2), col_fat=c)
                prova = f"{_fmt_pct_1(med * 100)[:-1]}% de {c}"
            else:
                regra = dict(_regra_padrao(), tipo="unidade", valor=round(med, 2), indicador=c)
                prova = f"{_fmt_rs(med)} por unidade de {c}"
            if minimo and minimo > 1:
                regra.update(gatilho_min=minimo, gatilho_col=c)
                prova += f", a partir de {_fmt_q(minimo)}"
            cand_m = (int(acerto), regra, prova + f": confere em {int(acerto)} de {int(com.sum())} vendedores com prêmio")
            if not melhor or cand_m[0] > melhor[0]:
                melhor = cand_m
            continue
        # Degrau: prêmio = valor x floor(x / k), com teto
        v_min = float(p[p > 0].min())
        for k in range(2, 51):
            calc = (x // k) * v_min
            teto = float(p.max())
            calc = calc.clip(upper=teto)
            ac = int((abs(calc[base] - p[base]) <= 0.01).sum())
            if ac >= 0.95 * base.sum() and (calc[base] > 0).sum() >= 3:
                regra = dict(_regra_padrao(), tipo="unidade", valor=v_min, degrau=k,
                             teto=teto if (p == teto).sum() >= 2 and teto > v_min else 0.0, indicador=c)
                prova = (f"{_fmt_rs(v_min)} a cada {k} de {c}" + (f", teto {_fmt_rs(regra['teto'])}" if regra["teto"] else "")
                         + f": confere em {ac} de {int(base.sum())} vendedores")
                if not melhor or ac > melhor[0]:
                    melhor = (ac, regra, prova)
                break
    if melhor:
        return melhor[1], melhor[2]
    return None, "nenhum padrão simples bate com o prêmio da planilha (pode ser ranking, faixas ou regra composta)"


def _col_premio_vendedor(cols_num):
    """Coluna que representa o prêmio: 'PREMI...'; senão total de cupons; senão a única coluna de cupons."""
    cols = list(cols_num or [])
    c = next((c for c in cols if "PREMI" in normalizar_texto(c)), None)
    if c:
        return c
    cup = [c for c in cols if "CUPO" in normalizar_texto(c) and "%" not in str(c)]
    tot = [c for c in cup if "TOTAL" in normalizar_texto(c)]
    if tot:
        return tot[0]
    return cup[0] if len(cup) == 1 else None


def _linha_premio_vendedor(df_v, cols_num, modelo):
    """'Sua premiação: X' quando há prêmio; 'Não premiou' quando a coluna existe e está zerada."""
    col = _col_premio_vendedor(cols_num)
    if not col or df_v is None or col not in df_v.columns:
        return None
    v = float(extrair_serie_numerica(df_v[col]).fillna(0.0).sum())
    if v > 0:
        tipo = tipo_coluna(col, df_v[col])
        valor = formatar_valor_unico(v, "moeda" if tipo == "moeda" else "dec")
        if "CUPO" in normalizar_texto(col):
            rot = "Seus cupons" if modelo == "fechamento" else "Seus cupons até agora"
        else:
            rot = "Sua premiação" if modelo == "fechamento" else "Sua premiação até agora"
        return f"<strong>{rot}:</strong> {valor}."
    return ("<strong>Não premiou</strong> nesta campanha." if modelo == "fechamento"
            else "<strong>Ainda não premiou</strong> nesta campanha.")


def _texto_gatilho_nao_batido(pendentes):
    partes = [f"{g['fq'](g['real'])} de {g['fq'](g['meta'])}{g['rot']}, {_fmt_pct_1(g['pct'])}" for g in pendentes]
    return "a meta Distribuidora não foi batida (" + "; ".join(partes) + ")"


def _fatos_modelo_vendedor(pac, modelo, bm, data_ref, regras):
    """Versão individual (vendedor): só os números dele, sem nome de colegas e sem IA."""
    fq, cm = bm["fq"], bm["com_meta"]
    linha_premio = _linha_premio_vendedor(bm["base"], bm["cols_num"], modelo)
    if _regra_ativa(pac.get("regra")) and pac["regra"]["tipo"] != "meta":
        linha_premio = None  # a regra de premiação traz o prêmio com mais detalhe
    gat_pend = _gatilho_pendente(pac)
    linhas_gat = _linhas_gatilho(pac, "VENDEDOR", modelo)
    if gat_pend and linha_premio and "Sua premiação" in linha_premio and modelo != "fechamento":
        linha_premio = linha_premio.rstrip(".") + " (depende da meta Distribuidora)."
    if modelo == "fechamento" and gat_pend:
        linha_premio = (f"<strong>Não premiou:</strong> {_texto_gatilho_nao_batido(gat_pend)}, e ela é condição "
                        f"para liberar o prêmio desta campanha.")
    if cm.empty:
        real_v = float(bm["base"]["_real"].sum())
        linhas = []
        if real_v > 0:
            linhas.append(f"<strong>Você não tem meta definida nesta campanha.</strong> Seu realizado: {fq(real_v)}.")
        elif not linha_premio:
            linhas.append("Sem meta e sem venda registradas para você nesta campanha.")
        if linha_premio:
            linhas.append(linha_premio)
        return linhas + linhas_gat
    r = cm.iloc[0]
    du_total, du_dec, du_rest, frac = _ritmo_info(data_ref)
    linhas = []
    if modelo == "fechamento":
        if r["_real"] <= 0:
            txt = f"<strong>Sua meta era {fq(r['_meta'])}</strong> e não houve venda registrada na campanha."
        else:
            txt = f"<strong>Seu resultado final:</strong> {fq(r['_real'])} de {fq(r['_meta'])} ({_fmt_pct_1(r['_pct'])})"
            txt += " - meta batida!" if r["_pct"] >= 100 else f"; faltaram {fq(r['_gap'])}."
        if gat_pend and r["_pct"] >= 100:
            linhas.append(txt)
            linhas.append(f"<strong>Você bateu sua meta, mas o prêmio não foi liberado:</strong> "
                          f"{_texto_gatilho_nao_batido(gat_pend)}, e ela é condição para liberar o prêmio desta campanha.")
            return linhas
        if r["_pct"] >= 100 and linha_premio and "Sua premiação" in linha_premio:
            # Bateu e ganhou: o prêmio vai na mesma linha do resultado
            linhas.append(txt + " " + linha_premio.replace("<strong>Sua premiação:</strong>", "<strong>Sua premiação:</strong>"))
        else:
            linhas.append(txt)
            if linha_premio:
                linhas.append(linha_premio)
        return linhas + linhas_gat
    if r["_pct"] >= 100:
        linhas.append(f"<strong>Meta batida:</strong> você está em {_fmt_pct_1(r['_pct'])} ({fq(r['_real'])} de {fq(r['_meta'])}).")
    else:
        if r["_real"] <= 0:
            txt = f"<strong>Sua meta é {fq(r['_meta'])}</strong> e ainda não há venda registrada para você."
        else:
            txt = (
                f"<strong>Faltam {fq(r['_gap'])} para bater a meta de {fq(r['_meta'])}.</strong> "
                f"Você está em {fq(r['_real'])} ({_fmt_pct_1(r['_pct'])})."
            )
        if 0 < frac < 1:
            esperado = r["_meta"] * frac
            if bm["tipo_real"] != "moeda":
                esperado = float(round(esperado))
            situacao = "à frente do calendário" if r["_real"] >= esperado else "abaixo do calendário"
            txt += (
                f" Pelo calendário ({_fmt_pct_1(frac * 100)} {_rotulo_periodo(data_ref)}), já deveria estar em cerca de {fq(esperado)}: "
                f"você está {situacao}."
            )
        if du_rest > 0:
            txt += f" Para bater: cerca de {_fmt_por_dia(bm, r['_gap'] / du_rest)} por dia útil nos {du_rest} dias úteis restantes."
        linhas.append(txt)
        if modelo == "atencao":
            if 0 < frac < 1 and r["_real"] > 0:
                proj_v = r["_pct"] / frac
                if proj_v >= 100:
                    linhas.append(f"<strong>No ritmo atual</strong>, você bate a meta (projeção de {_fmt_pct_1(proj_v)}).")
                else:
                    linhas.append(f"<strong>No ritmo atual</strong>, você fecha em {_fmt_pct_1(proj_v)} da meta: é preciso acelerar.")
    ev = _evolucao_desde_foto(bm, "SUPERVISOR", pac.get("titulo", ""), pac.get("data_base"))
    if ev.get("travados"):
        m_data = re.search(r"desde (\d\d/\d\d)", ev["travados"])
        linhas.append(f"<strong>Atenção:</strong> nenhuma venda nova desde {m_data.group(1) if m_data else 'a última atualização'}.")
    elif ev.get("resumo"):
        linhas.append(ev["resumo"].replace(", considerando 1 vendedor(es) com dados nas duas datas", ""))
    if linha_premio and (r["_pct"] >= 100 or "Sua premiação" in linha_premio):
        linhas.append(linha_premio)
    return linhas + linhas_gat


def _resumo_numeros_vendedor(pac, modelo="parcial"):
    """Campanha sem meta/realizado identificados: números do vendedor (só os diferentes de zero) + premiação."""
    df_v = pac.get("df_bruto_vendedores")
    cols_num = [c for c in pac.get("cols_num", []) if df_v is not None and c in df_v.columns]
    if df_v is None or df_v.empty or not cols_num:
        return []
    col_premio = _col_premio_vendedor(cols_num)
    partes = []
    for c in cols_num:
        if c == col_premio:
            continue
        v = extrair_serie_numerica(df_v[c]).dropna()
        if v.empty:
            continue
        tipo = tipo_coluna(c, df_v[c])
        valor = float(v.mean() if tipo == "pct" else v.sum())
        txt_v = formatar_valor_unico(valor, tipo)
        if abs(valor) < 1e-9 or not re.search(r"[1-9]", txt_v):
            continue  # não mostra zeros (evita "R$ 0,00" para o vendedor)
        partes.append(f"{html.escape(str(c).strip().capitalize())}: {txt_v}")
    linhas = ["<strong>Seus números nesta campanha:</strong> " + " · ".join(partes) + "."] if partes else []
    linha_premio = _linha_premio_vendedor(df_v, cols_num, modelo)
    if _regra_ativa(pac.get("regra")) and pac["regra"]["tipo"] != "meta":
        linha_premio = None
    gat_pend = _gatilho_pendente(pac)
    if modelo == "fechamento" and gat_pend:
        linha_premio = (f"<strong>Não premiou:</strong> {_texto_gatilho_nao_batido(gat_pend)}, e ela é condição "
                        f"para liberar o prêmio desta campanha.")
    elif gat_pend and linha_premio and "Sua premiação" in linha_premio:
        linha_premio = linha_premio.rstrip(".") + " (depende da meta Distribuidora)."
    if linha_premio:
        linhas.append(linha_premio)
    if not linhas:
        linhas.append("Sem venda registrada para você nesta campanha até agora.")
    return linhas + _linhas_gatilho(pac, "VENDEDOR", modelo)


def calcular_fatos_modelo(pac, papel, modelo, data_ref=None, regras=None, cfg_indicadores=None):
    bm = _base_modelo(pac, cfg_indicadores)
    if not bm:
        return _resumo_numeros_vendedor(pac, modelo) if papel == "VENDEDOR" else []
    if papel == "VENDEDOR":
        return _fatos_modelo_vendedor(pac, modelo, bm, data_ref, regras)
    if modelo == "atencao":
        linhas = _fatos_modelo_atencao(pac, papel, bm, data_ref)
    elif modelo == "reta_final":
        linhas = _fatos_modelo_reta_final(pac, papel, bm, data_ref, regras)
    else:
        linhas = _fatos_modelo_fechamento(pac, papel, bm, regras)
    if bm["nome_ind"] and linhas:
        linhas = [MARCADOR_SUBTITULO + f"{bm['nome_ind']} (indicador principal)"] + linhas
    return linhas


def _insights_modo_trade(pac, config_insights, papel="TRADE"):
    """Visões gerenciais: Acumulado aberto (Trade: por gerência; Gerente: por equipe);
    Funil e Ranking abertos por gerência na Visão Trade. Outros casos usam o padrão (retorna None)."""
    cfg = ((config_insights or {}).get("overrides_camp") or {}).get(pac.get("titulo")) or {}
    modo = cfg.get("modo", (config_insights or {}).get("modo", MODOS_INSIGHT[0]))
    if modo == MODOS_INSIGHT[4]:
        pass
    elif papel != "TRADE" or modo not in (MODOS_INSIGHT[2], MODOS_INSIGHT[3]):
        return None
    df = pac.get("df_bruto_vendedores")
    cols_num = pac.get("cols_num", [])
    if df is None or df.empty or not cols_num:
        return None

    def txt_col(col, vazio):
        return (df[col].fillna("").astype(str).str.strip().replace("", vazio) if col in df.columns
                else pd.Series([vazio] * len(df), index=df.index))

    ger = txt_col("GERENCIA", "Sem gerência")
    eq = txt_col("EQUIPE", "Sem equipe")
    nome = txt_col("VENDEDOR", "").apply(extrair_nome_pessoa_limpo)
    col_a = cfg.get("col_a") if cfg.get("col_a") in cols_num else None
    col_meta, _ = _detectar_colunas_meta_realizado(df, cols_num)
    com_meta = (extrair_serie_numerica(df[col_meta]).fillna(0.0) > 0) if col_meta else pd.Series(True, index=df.index)

    if modo == MODOS_INSIGHT[4]:
        # Acumulado: total + aberto (Trade -> gerências com a maior equipe; Gerente -> equipes)
        if not col_a:
            return None
        val = extrair_serie_numerica(df[col_a]).fillna(0.0)
        tipo = tipo_coluna(col_a, df[col_a])
        agreg = "mean" if tipo == "pct" else "sum"
        total = float(val.mean() if agreg == "mean" else val.sum())
        if abs(total) < 1e-9:
            return []

        def fmt(x):
            return formatar_valor_unico(x, tipo)

        media = float(val.mean())
        fmt_media = _fmt_pct_1(media)[:-1] if tipo == "int" else fmt(media)
        n_com = int((val != 0).sum())
        cab = (
            f"<strong>Acumulado ({html.escape(col_a)}):</strong> total de <strong>{fmt(total)}</strong> · "
            f"{n_com} de {len(val)} vendedor(es) com valor (média de {fmt_media} por vendedor)."
        )
        grupo = ger if papel == "TRADE" else eq
        por = val.groupby(grupo).agg(agreg).sort_values(ascending=False)
        itens, sem = [], []
        for g, v in por.items():
            if abs(float(v)) < 1e-9:
                sem.append(html.escape(str(g)))
                continue
            txt = f"<strong>{html.escape(str(g))}:</strong> {fmt(v)}"
            if agreg == "sum":
                txt += f" ({_fmt_pct_1(float(v) / total * 100)} do total)"
            n_g = int(((grupo == g) & (val != 0)).sum())
            txt += f" · {n_g} vendedor(es) com valor"
            if papel == "TRADE":
                sub = val[ger == g].groupby(eq[ger == g]).agg(agreg).sort_values(ascending=False)
                if len(sub) >= 2 and float(sub.iloc[0]) > 0:
                    txt += f" · maior equipe: {html.escape(str(sub.index[0]))} ({fmt(sub.iloc[0])})"
            itens.append(txt)
        if sem:
            itens.append("<strong>Sem resultado:</strong> " + ", ".join(sem))
        rotulo = "Por gerência" if papel == "TRADE" else "Por equipe"
        return [cab + f"<br><em>{rotulo}:</em><br>" + "<br>".join(f"&nbsp;&nbsp;&bull; {i}" for i in itens)]

    if modo == MODOS_INSIGHT[3]:
        col_pct = col_a if (col_a and tipo_coluna(col_a, df[col_a]) == "pct") else next(
            (c for c in cols_num if tipo_coluna(c, df[c]) == "pct"), None
        )
        if not col_pct:
            return None
        v = extrair_serie_numerica(df[col_pct]).fillna(0.0) * 100
        faixas = [
            ("100%+ (meta batida)", v >= 100),
            ("75% a 99% (quase lá)", (v >= 75) & (v < 100)),
            ("50% a 74%", (v >= 50) & (v < 75)),
            ("1% a 49%", (v > 0) & (v < 50)),
            ("0% (sem pontuação)", v <= 0),
        ]
        itens = []
        for rotulo, mascara in faixas:
            mascara = mascara & com_meta
            n = int(mascara.sum())
            if not n:
                continue
            cont = ger[mascara].value_counts()
            itens.append(
                f"<strong>{rotulo}:</strong> {n} vend. ("
                + " · ".join(f"{html.escape(str(g))} {int(c)}" for g, c in cont.items()) + ")"
            )
        if not itens:
            return []
        return [f"<strong>Funil ({html.escape(col_pct)}) por gerência:</strong><br>"
                + "<br>".join(f"&nbsp;&nbsp;&bull; {i}" for i in itens)]

    if not col_a:
        return None
    val = extrair_serie_numerica(df[col_a])
    tipo = tipo_coluna(col_a, df[col_a])
    rg_rank = pac.get("regra") or {}
    n_top, minimo_rk = 3, 0.0
    if _regra_ativa(rg_rank) and rg_rank.get("tipo") == "ranking":  # segue o nº de premiados e o mínimo da regra
        n_top, minimo_rk = int(rg_rank.get("ranking_n") or 3), float(rg_rank.get("ranking_minimo") or 0)
    top = val[(val > 0) & (val >= minimo_rk) & com_meta].sort_values(ascending=False).head(n_top)
    podio = [
        f"{i + 1}º {html.escape(nome[idx])} - {html.escape(eq[idx])} / {html.escape(ger[idx])} "
        f"({formatar_valor_unico(val[idx], tipo)})"
        for i, idx in enumerate(top.index)
    ]
    return [f"<strong>Melhores ({html.escape(col_a)}):</strong> " + " · ".join(podio)] if podio else []


def _remover_titulo_campanha(texto, titulo):
    """Tira o nome da campanha de dentro da linha (ele já aparece no título da seção)."""
    t = html.escape(str(titulo))
    s = str(texto)
    for velho, novo in (
        (f"<strong>{t}</strong>: ", ""),
        (f"<strong>{t}</strong> ", ""),
        (f"<strong>{t} (", "<strong>Comparativo ("),
        (f"<strong>{t} ", "<strong>"),
        (f" em {t}", ""),
        (f" {t}", ""),
        (t, ""),
    ):
        s = s.replace(velho, novo)
    return s.replace("<strong></strong>", "").strip()


def gerar_insights_destinatario(papel, nome_pessoa, pacotes_pessoa, config_insights=None, modelo="parcial"):
    """
    Retorna uma lista com:
      - textos gerais (str), ex.: "Sua regional está elegível em N campanhas";
      - uma seção por campanha (dict: titulo, cor, itens).
    Gerente/Supervisor: fatos de meta x realizado (só vendedores) + insight do modo escolhido.
    Vendedor: apenas o insight padrão existente (sem IA), agrupado por campanha.
    """
    if not pacotes_pessoa:
        return []

    total_camps = len(pacotes_pessoa)
    if papel == "TRADE":
        gerais = [f"Visão Trade: <strong>{total_camps} campanha(s)</strong> analisada(s)."]
    elif papel == "GERENTE":
        gerais = [f"Sua regional está elegível em <strong>{total_camps} campanha(s)</strong> ativa(s) neste ciclo."]
    elif papel == "SUPERVISOR":
        gerais = [f"Sua equipe participa de <strong>{total_camps} campanha(s)</strong> elegível(is) neste acompanhamento."]
    else:
        gerais = [f"Você possui resultados apurados em <strong>{total_camps} campanha(s)</strong> elegível(is)."]

    secoes = []
    papel_legado = "GERENTE" if papel == "TRADE" else papel
    try:
        for pac in pacotes_pessoa:
            _UNIDADE_CAMPANHA["valor"] = pac.get("_unidade") or ""
            sec = _secao_insight_campanha(pac, papel, papel_legado, nome_pessoa, config_insights, modelo)
            if sec:
                secoes.append(sec)
    finally:
        _UNIDADE_CAMPANHA["valor"] = ""
    return gerais + secoes


def _secao_insight_campanha(pac, papel, papel_legado, nome_pessoa, config_insights, modelo):
    cfg_camp = ((config_insights or {}).get("overrides_camp") or {}).get(pac["titulo"]) or {}
    cfg_ind = cfg_camp.get("indicadores")
    pac["_cfg_ind"] = cfg_ind  # indicador principal (o texto da regra não repete os números dele)
    itens = []
    if modelo in MODELOS_INSIGHT_EMAIL and modelo != "parcial":
        # Pontos de Atenção / Reta Final / Fechamento: conteúdo próprio (a "Visão de insight" da ⚙️ é só da Parcial)
        itens = calcular_fatos_modelo(pac, papel, modelo, data_ref=pac.get("data_base"),
                                      regras=pac.get("regras_mecanica"), cfg_indicadores=cfg_ind)
        if papel != "VENDEDOR":
            itens = _linhas_gatilho(pac, papel, modelo, cfg_ind) + list(itens or []) + _linhas_extras_gestor(pac, papel, modelo, cfg_ind)
        itens = list(itens or []) + linhas_regra_premiacao(pac, papel, modelo)
        itens = [i for i in itens if i]
        return {"titulo": pac["titulo"], "cor": pac.get("cor_fundo") or "#64748b", "itens": itens} if itens else None
    if papel in ("GERENTE", "SUPERVISOR", "TRADE"):
        pac["_fatos"] = calcular_fatos_campanha(pac, papel, data_ref=pac.get("data_base"),
                                                regras=pac.get("regras_mecanica"), cfg_indicadores=cfg_ind)
        itens.extend(pac["_fatos"])
    if papel == "VENDEDOR":
        itens.extend(calcular_fatos_modelo(pac, "VENDEDOR", "parcial", data_ref=pac.get("data_base"),
                                           cfg_indicadores=cfg_ind))
    modo_cfg = cfg_camp.get("modo", (config_insights or {}).get("modo", MODOS_INSIGHT[0]))
    modo_ef = _modo_efetivo(pac, modo_cfg) if papel != "VENDEDOR" else modo_cfg
    novos = _insights_modo_novo(pac, modo_ef, papel, cfg_camp) if modo_ef in MODOS_INSIGHT[5:] else None
    if papel == "VENDEDOR" and itens:
        legado = []  # o texto individual já cobre meta e prêmio (evita repetir "meta batida"/"premiação acumulada")
    elif novos is not None and modo_cfg != MODOS_INSIGHT[0]:
        legado = novos  # modo novo escolhido: substitui a visão adicional antiga
    else:
        cfg_trade = config_insights
        if modo_ef in MODOS_INSIGHT[1:5] and modo_ef != modo_cfg:  # "Pela regra" virou um dos modos antigos
            ov = dict((config_insights or {}).get("overrides_camp") or {})
            ov[pac["titulo"]] = dict(cfg_camp, modo=modo_ef, col_a=_col_modo_pela_regra(pac, modo_ef) or cfg_camp.get("col_a", ""))
            cfg_trade = dict(config_insights or {}, overrides_camp=ov)
        legado = _insights_modo_trade(pac, cfg_trade, papel) if papel in ("TRADE", "GERENTE") else None
        if legado is None:
            legado = _gerar_insights_legado(papel_legado, nome_pessoa, [pac], config_insights=cfg_trade)[1:]
        legado = list(legado) + list(novos or [])  # Automático + regra confirmada: soma a análise da regra
    itens.extend(_remover_titulo_campanha(i, pac["titulo"]) for i in legado)
    if papel != "VENDEDOR":
        itens = _linhas_gatilho(pac, papel, modelo, cfg_ind) + itens + _linhas_extras_gestor(pac, papel, modelo, cfg_ind)
    itens = itens + linhas_regra_premiacao(pac, papel, modelo)
    itens = [i for i in itens if i]
    return {"titulo": pac["titulo"], "cor": pac.get("cor_fundo") or "#64748b", "itens": itens} if itens else None


# ----------------------------------------------------------------------------------------------
# Análises novas (Degraus, Cupons, Meta com extra) e "Pela regra de premiação"
# ----------------------------------------------------------------------------------------------
def _modo_efetivo(pac, modo_cfg):
    """'Pela regra' (ou Automático com regra confirmada) -> análise que combina com a regra."""
    regra = pac.get("regra") or {}
    if modo_cfg not in (MODOS_INSIGHT[0], MODOS_INSIGHT[8]):
        return modo_cfg
    if not _regra_ativa(regra):
        if modo_cfg == MODOS_INSIGHT[8] and any("CUPO" in normalizar_texto(c) for c in pac.get("cols_num", [])):
            return MODOS_INSIGHT[6]
        return MODOS_INSIGHT[0]
    t = regra.get("tipo")
    if t == "unidade" and int(regra.get("degrau") or 1) > 1:
        return MODOS_INSIGHT[5]
    if t == "meta" and float(regra.get("extra_pct") or 0) > 0:
        return MODOS_INSIGHT[7]
    if modo_cfg == MODOS_INSIGHT[0]:
        return MODOS_INSIGHT[0]  # Automático: os modos antigos continuam como estão
    if t == "faixas":
        return MODOS_INSIGHT[3]
    if t == "percentual":
        return MODOS_INSIGHT[4]
    return MODOS_INSIGHT[0]  # ranking/meta simples: as linhas da regra já cobrem


def _col_modo_pela_regra(pac, modo):
    regra = pac.get("regra") or {}
    if modo == MODOS_INSIGHT[4]:
        return regra.get("col_fat") or regra.get("indicador") or ""
    return regra.get("indicador") or ""


def _grupos_gestor(df, papel):
    def txt(col, vazio):
        return (df[col].fillna("").astype(str).str.strip().replace("", vazio) if col in df.columns
                else pd.Series([vazio] * len(df), index=df.index))
    nome = txt("VENDEDOR", "").apply(extrair_nome_pessoa_limpo)
    grupo = txt("GERENCIA", "Sem gerência") if papel == "TRADE" else (txt("EQUIPE", "Sem equipe") if papel == "GERENTE" else None)
    return nome, grupo


def _insights_modo_novo(pac, modo, papel, cfg_camp):
    df = pac.get("df_bruto_vendedores")
    cols_num = pac.get("cols_num", [])
    if df is None or df.empty or not cols_num:
        return None
    regra = _normalizar_regra(pac.get("regra"))
    if modo == MODOS_INSIGHT[5]:
        return _analise_degraus(df, cols_num, regra, papel, cfg_camp)
    if modo == MODOS_INSIGHT[6]:
        return _analise_cupons(df, cols_num, papel, cfg_camp)
    if modo == MODOS_INSIGHT[7]:
        return _analise_meta_extra(pac, regra, papel)
    return None


def _analise_degraus(df, cols_num, regra, papel, cfg_camp):
    if regra["tipo"] != "unidade" or regra["degrau"] <= 1 or regra["valor"] <= 0:
        return [("<strong>Degraus:</strong> defina na seção 5 da ⚙️ a regra \"por unidade\" com o degrau "
                 "(a cada quantas unidades paga) para esta análise.")]
    col = cfg_camp.get("col_a") if cfg_camp.get("col_a") in cols_num else _col_indicador_regra(regra, df, cols_num, None)
    if not col or col not in df.columns:
        return None
    q = extrair_serie_numerica(df[col]).fillna(0.0)
    n_deg = regra["degrau"]
    max_deg = int(regra["teto"] // regra["valor"]) if regra["teto"] else None
    degraus = (q // n_deg).astype(int)
    if max_deg:
        degraus = degraus.clip(upper=max_deg)
    no_teto = (degraus >= max_deg) if max_deg else pd.Series(False, index=df.index)
    falta = ((degraus + 1) * n_deg - q).where(~no_teto)
    unid = _rotulo_unidade(col)
    fq = lambda v: _fmt_qtd(v, tipo_coluna(col, df[col]), unid)
    pagos = int(degraus.sum())
    linhas = [f"<strong>Degraus (a cada {fq(n_deg)} = {_fmt_rs(regra['valor'])}"
              + (f", até {_fmt_rs(regra['teto'])}" if regra["teto"] else "") + f"):</strong> "
              + (f"{pagos} degrau(s) conquistado(s) ({_fmt_rs(pagos * regra['valor'])}) · "
                 f"{int((degraus > 0).sum())} vendedor(es) já pagando" if pagos else "ninguém completou o primeiro degrau ainda")
              + (f" · {int(no_teto.sum())} no teto" if no_teto.any() else "") + "."]
    nome, grupo = _grupos_gestor(df, papel)
    perto = falta[(falta > 0) & (falta <= max(2, n_deg * 0.2)) & (q > 0)].sort_values()
    if not perto.empty:
        if papel == "SUPERVISOR":
            linhas.append("<strong>Perto do próximo degrau:</strong> " + " · ".join(
                f"{html.escape(nome[i])} a {fq(falta[i])}" for i in perto.index[:5]) + ".")
        else:
            cont = grupo[perto.index].value_counts()
            linhas.append(f"<strong>Perto do próximo degrau:</strong> {len(perto)} vendedor(es) a até "
                          f"{fq(max(2, n_deg * 0.2))} de mais {_fmt_rs(regra['valor'])} (" + " · ".join(
                              f"{html.escape(str(g))} {int(c)}" for g, c in cont.items()) + ").")
    return linhas


def _analise_cupons(df, cols_num, papel, cfg_camp):
    col = cfg_camp.get("col_a") if cfg_camp.get("col_a") in cols_num else next(
        (c for c in cols_num if "CUPO" in normalizar_texto(c)), None)
    if not col or col not in df.columns:
        return None
    cup = extrair_serie_numerica(df[col]).fillna(0.0)
    validos = cup.apply(lambda v: float(int(v)) if v > 0 else 0.0)  # sorteio conta cupom inteiro
    total = float(validos.sum())
    if total <= 0:
        return ["<strong>Cupons:</strong> nenhum cupom completo ainda."]
    nome, grupo = _grupos_gestor(df, papel)
    linhas = [f"<strong>Cupons ({html.escape(col)}):</strong> {int(total)} cupom(ns) completo(s) no sorteio · "
              f"{int((validos > 0).sum())} vendedor(es) concorrendo"
              + (f" · {int((cup == 0).sum())} sem cupom" if (cup == 0).any() else "") + "."]
    if grupo is not None:
        por = validos.groupby(grupo).sum().sort_values(ascending=False)
        por = por[por > 0]
        linhas.append("<strong>Chances por " + ("gerência" if papel == "TRADE" else "equipe") + ":</strong> "
                      + " · ".join(f"{html.escape(str(g))} {_fmt_pct_1(v / total * 100)}" for g, v in por.head(6).items()) + ".")
    top = validos[validos > 0].sort_values(ascending=False).head(5)
    if not top.empty:
        linhas.append("<strong>Mais chances:</strong> " + " · ".join(
            f"{html.escape(nome[i])} {int(validos[i])} ({_fmt_pct_1(validos[i] / total * 100)})" for i in top.index) + ".")
    frac = cup - cup.apply(lambda v: float(int(v)))
    perto = frac[(frac >= 0.7)].sort_values(ascending=False)
    if not perto.empty:
        linhas.append(f"<strong>Perto do próximo cupom:</strong> {len(perto)} vendedor(es) com 70% ou mais do "
                      "próximo cupom" + (": " + " · ".join(html.escape(nome[i]) for i in perto.index[:5])
                                         if papel == "SUPERVISOR" else "") + ".")
    return linhas


def _analise_meta_extra(pac, regra, papel):
    if regra["tipo"] != "meta" or regra["extra_pct"] <= 0:
        return [("<strong>Meta com extra:</strong> defina na seção 5 da ⚙️ a regra \"bateu a meta\" com o "
                 "adicional (a cada X% acima, + R$) para esta análise.")]
    bm = _base_modelo(pac, None)
    if not bm or bm["com_meta"].empty:
        return None
    cm = bm["com_meta"]
    fq = bm["fq"]
    bateram = cm[cm["_pct"] >= 100]
    niveis = ((bateram["_pct"] - 100) // regra["extra_pct"]).astype(int)
    extra_tot = float(niveis.sum() * regra["extra_valor"])
    pct_extra = f"{regra['extra_pct']:g}".replace(".", ",")
    linhas = [f"<strong>Meta com extra (+{_fmt_rs(regra['extra_valor'])} a cada {pct_extra}% "
              f"acima):</strong> {len(bateram)} de {len(cm)} bateram a meta"
              + (f" · {int((niveis > 0).sum())} já ganham extra ({_fmt_rs(extra_tot)})" if extra_tot else "") + "."]
    if not bateram.empty:
        prox_pct = 100 + (niveis + 1) * regra["extra_pct"]
        falta = (bateram["_meta"] * prox_pct / 100 - bateram["_real"]).clip(lower=0)
        perto = falta.sort_values().head(5)
        nomes = bateram.loc[perto.index, "_nome"]
        linhas.append("<strong>Perto do próximo adicional:</strong> " + " · ".join(
            f"{html.escape(n)} a {fq(f)}" for n, f in zip(nomes, perto)) + ".")
    return linhas


def _linhas_extras_gestor(pac, papel, modelo, cfg_ind):
    """Linhas que valem para qualquer análise: vendedores sem meta com venda e prêmio do cargo."""
    linhas = []
    bm = _base_modelo(pac, cfg_ind)
    if bm and modelo != "fechamento":
        b = bm["base"]
        sem = b[(b["_meta"] <= 0) & (b["_real"] > 0) & (~b["_vago"])]
        if len(sem) and bm["meta_tot"] > 0:
            nomes = " · ".join(html.escape(n) for n in sem.sort_values("_real", ascending=False)["_nome"].head(5))
            linhas.append(f"<strong>Venderam sem meta:</strong> {len(sem)} vendedor(es) somam {bm['fq'](float(sem['_real'].sum()))} "
                          f"mas estão sem meta, então não contam para a campanha"
                          + (f": {nomes}" if papel != "TRADE" else "") + ". Se deveriam participar, vale revisar as metas.")
    regra = _normalizar_regra(pac.get("regra"))
    if regra.get("status") != "sugerida_ia":
        valor = regra["valor_supervisor"] if papel == "SUPERVISOR" else (regra["valor_gerente"] if papel == "GERENTE" else 0)
        if valor > 0:
            cargo = "supervisor" if papel == "SUPERVISOR" else "gerente"
            txt = f"<strong>Prêmio do {cargo} pela mecânica:</strong> {_fmt_rs(valor)}"
            if regra.get("cond_gestores"):
                txt += f" ({html.escape(regra['cond_gestores'])})"
            if bm and bm["meta_tot"] > 0:
                txt += (f". Hoje a {'equipe' if papel == 'SUPERVISOR' else 'gerência'} está em "
                        f"{bm['fq'](bm['real_tot'])} de {bm['fq'](bm['meta_tot'])} ({_fmt_pct_1(bm['real_tot'] / bm['meta_tot'] * 100)})")
            if _gatilho_pendente(pac):
                txt += "; também depende da Meta Distribuidora"
            linhas.append(txt + ".")
    return linhas


def montar_corpo_email_html(
    destinatario_info,
    mensagem_usuario,
    insights_lista,
    pacotes_pessoa,
    incluir_tabelas_no_corpo=False,
    cor_tema="#1F36C7",
):
    primeiro_nome = extrair_nome_pessoa_limpo(destinatario_info["nome"], apenas_primeiro=True) or "Olá"
    papel = destinatario_info["papel"]
    escopo_label = {
        "GERENTE": f"Regional: {destinatario_info['gerencia']}",
        "SUPERVISOR": f"Supervisão / Equipe: {destinatario_info['equipe']} ({destinatario_info['gerencia']})",
        "VENDEDOR": f"Acompanhamento Individual · Cód. {destinatario_info['cod']} ({destinatario_info['equipe']})",
    }.get(papel, destinatario_info["gerencia"])

    bloco_msg = ""
    if mensagem_usuario and mensagem_usuario.strip():
        msg_html = html.escape(mensagem_usuario.strip()).replace("\n", "<br>")
        bloco_msg = f"""
        <div style="margin:14px 0; font-size:14px; line-height:1.55; color:#1e293b;">
            {msg_html}
        </div>
        """

    bloco_insights = ""
    if insights_lista:
        estilo_li = "margin-bottom:6px; color:#1e293b; font-size:13.5px; line-height:1.45;"
        gerais = [i for i in insights_lista if not isinstance(i, dict)]
        secoes = [i for i in insights_lista if isinstance(i, dict) and i.get("itens")]

        html_gerais = ""
        if gerais:
            html_gerais = (
                '<ul style="margin:0 0 4px 0; padding-left:18px;">'
                + "".join(f'<li style="{estilo_li}">{ins}</li>' for ins in gerais)
                + "</ul>"
            )

        html_secoes = "".join(
            f'<div style="margin:12px 0 0 0; padding:2px 0 2px 10px; '
            f'border-left:3px solid {sec.get("cor") or "#64748b"};">'
            f'<div style="font-weight:bold; font-size:13.5px; color:#0f172a; margin-bottom:5px;">'
            f'{html.escape(str(sec.get("titulo", "")))}</div>'
            f'<ul style="margin:0; padding-left:18px;">'
            + "".join(_li_insight(ins, estilo_li) for ins in sec["itens"])
            + "</ul></div>"
            for sec in secoes
        )

        bloco_insights = f"""
        <div style="margin:16px 0; padding:14px 16px; background:#f8fafc;
                    border-left:4px solid {cor_tema}; border-radius:0 8px 8px 0;">
            <div style="font-weight:bold; font-size:14px; color:#0f172a; margin-bottom:8px;">
                Destaques e Insights da Atualização
            </div>
            {html_gerais}
            {html_secoes}
        </div>
        """

    bloco_tabelas = ""
    if incluir_tabelas_no_corpo and pacotes_pessoa:
        cards = []
        for pac in pacotes_pessoa:
            cards.append(
                gerar_card(
                    pac["titulo"],
                    pac["df_formatado"],
                    pac["cor_fundo"],
                    pac["cor_texto"],
                    "",
                )
            )
        bloco_tabelas = '<div style="margin-top:18px;">' + "".join(cards) + "</div>"

    return f"""
    <div style="font-family:Arial,sans-serif; max-width:900px; color:#1e293b;">
      <div style="background:{cor_tema}; color:#ffffff; padding:14px 18px; border-radius:8px 8px 0 0;">
        <div style="font-size:17px; font-weight:bold;">Atualização de Campanhas Trade — Distribuidora Exemplo</div>
        <div style="font-size:12px; opacity:0.92; margin-top:3px;">{html.escape(escopo_label)} · {datetime.now().strftime('%d/%m/%Y')}</div>
      </div>
      <div style="padding:18px; border:1px solid #e2e8f0; border-top:none; border-radius:0 0 8px 8px; background:#ffffff;">
        <p style="margin:0 0 10px 0; font-size:14.5px;">Olá, <strong>{html.escape(primeiro_nome)}</strong>!</p>
        {bloco_msg}
        {bloco_insights}
        {bloco_tabelas}
        <p style="margin:18px 0 0 0; font-size:12.5px; color:#64748b;">
          Em caso de dúvidas sobre regras ou apuração, procure o time de Trade Marketing.
        </p>
      </div>
    </div>
    """

def preparar_pacote_email_destinatario(
    destinatario,
    campanhas_elegiveis_gerencia,
    todos_arquivos,
    df_banco,
    incluir_mecanica,
    ocultar_zerados,
    col_zerados_principal,
    overrides_zerados_camp,
    apenas_vendedores_total,
    formato_anexo,
    mensagem_base,
    incluir_insights,
    config_insights=None,
    equipes_por_campanha=None,
    alertas_zerados=True,
    mecanica_por_campanha=None,
    usar_ia=False,
    modelo_insight="parcial",
    nivel_ia="baixo",
):
    OPCAO_ULTIMA_COL = OPCAO_ULTIMA_COL_ZERADOS
    papel = destinatario["papel"]
    ger_dest = destinatario["gerencia"]
    eq_dest = destinatario["equipe"]
    cod_dest = destinatario["cod"]
    equipes_por_campanha = equipes_por_campanha or {}

    pacotes = []

    # Leitura da mecânica pela IA: SOMENTE para Gerente/Supervisor (vendedor nunca recebe conteúdo de IA)
    prov_ia, key_ia, _ = obter_credencial_ia_ativa()
    usar_mecanica_ia = (
        usar_ia and incluir_insights and papel in ("GERENTE", "SUPERVISOR") and prov_ia == "gemini" and bool(key_ia)
    )

    for nome_camp in campanhas_elegiveis_gerencia:
        eqs_restritas = equipes_por_campanha.get(nome_camp, [])
        if eqs_restritas and papel in ("SUPERVISOR", "VENDEDOR"):
            if eq_dest not in eqs_restritas:
                continue

        cam_arq = todos_arquivos.get(nome_camp)
        if not cam_arq or not os.path.exists(cam_arq):
            continue

        mt = os.path.getmtime(cam_arq)
        df_res, _, _, err = ler_campanha_dinamica(cam_arq, mt)
        if err or df_res.empty:
            continue

        df_enr, anc = enriquecer_com_banco(df_res, df_banco, nome_camp)
        df_ranking_camp = _base_ranking_campanha(nome_camp, df_enr)
        n_gestao_calc = int(df_enr.attrs.get("linhas_gestao_calculadas", 0))
        registrar_foto_campanha(nome_camp, df_enr, anc, date.fromtimestamp(mt))

        if papel == "GERENTE":
            if "GERENCIA" in df_enr.columns:
                df_enr = df_enr[df_enr["GERENCIA"].fillna("").astype(str).str.strip() == ger_dest]
            if eqs_restritas and "EQUIPE" in df_enr.columns:
                df_enr = df_enr[df_enr["EQUIPE"].fillna("").astype(str).str.strip().isin(eqs_restritas)]
        elif papel == "SUPERVISOR":
            if "EQUIPE" in df_enr.columns and eq_dest:
                df_enr = df_enr[df_enr["EQUIPE"].fillna("").astype(str).str.strip() == eq_dest]
            elif "GERENCIA" in df_enr.columns:
                df_enr = df_enr[df_enr["GERENCIA"].fillna("").astype(str).str.strip() == ger_dest]
        else:
            if "COD" in df_enr.columns and cod_dest:
                df_enr = df_enr[df_enr["COD"].fillna("").astype(str).str.strip() == cod_dest]

        cols_din = [c for c in df_enr.columns if c not in anc]
        cols_num = [c for c in cols_din if extrair_serie_numerica(df_enr[c]).notna().any()]

        alerta_estrutura = ""
        col_ref_usada = None
        df_calc_insight = df_enr.copy()  # insights usam todos (zerados só somem da tabela)

        if ocultar_zerados and cols_num and papel in ("GERENTE", "SUPERVISOR"):
            regra_camp = (overrides_zerados_camp or {}).get(nome_camp, col_zerados_principal)

            if regra_camp == OPCAO_NAO_OCULTAR_CONFIG:
                pass
            elif regra_camp == "(Não ocultar zerados nesta campanha)":
                alerta_estrutura = (
                    f"Esta campanha nao possui '{col_zerados_principal}' - exibindo todos os participantes."
                )
            elif regra_camp in (OPCAO_ULTIMA_COL, OPCAO_ZERADOS_ANTIGA):
                df_enr = df_enr[_mascara_nao_zerado(df_enr, regra_camp, cols_num)]
                if nome_camp in (overrides_zerados_camp or {}):
                    alerta_estrutura = (
                        f"Campanha sem '{col_zerados_principal}' - ocultadas só as linhas sem nenhum valor."
                    )
            elif regra_camp in cols_num:
                col_ref_usada = regra_camp
                s_ref = extrair_serie_numerica(df_enr[col_ref_usada]).fillna(0.0)
                df_enr = df_enr[s_ref != 0.0]
                if nome_camp in (overrides_zerados_camp or {}):
                    alerta_estrutura = (
                        f"Campanha sem '{col_zerados_principal}' - zerados filtrados exclusivamente por '{col_ref_usada}'."
                    )

        if not alertas_zerados:
            alerta_estrutura = ""
        if n_gestao_calc and papel in ("GERENTE", "SUPERVISOR"):
            alerta_estrutura = (alerta_estrutura + " | " if alerta_estrutura else "") + "Linhas de Gerente/Supervisor sem valores na planilha foram calculadas pela soma dos vendedores."

        if df_enr.empty:
            continue

        if cols_num and len(df_enr) > 1:
            col_ord = col_ref_usada if (col_ref_usada and col_ref_usada in cols_num) else cols_num[-1]
            df_enr = df_enr.assign(_ord=extrair_serie_numerica(df_enr[col_ord])).sort_values(
                by="_ord", ascending=False, na_position="last"
            ).drop(columns=["_ord"])

        ord_cols = list(dict.fromkeys([c for c in anc if c in df_enr.columns] + cols_din))
        df_tab = df_enr[ord_cols].copy()

        if len(df_tab) > 1:
            linha_tot = calcular_linha_totais(
                df_enr, "TOTAL", cols_num, ord_cols, apenas_vendedores=apenas_vendedores_total
            )
            df_tab_com_total = pd.concat([df_tab, pd.DataFrame([linha_tot])], ignore_index=True)
        else:
            df_tab_com_total = df_tab

        df_tab_fmt = formatar_valores_df(df_tab_com_total, cols_num, df_enr)
        cor_camp = identificar_cor_marca(nome_camp)
        cor_tx_camp = calcular_contraste_texto(cor_camp)
        incluir_mec_camp = (
            mecanica_por_campanha.get(nome_camp, incluir_mecanica)
            if mecanica_por_campanha is not None else incluir_mecanica
        )
        _, _, imgs_mec = extrair_imagens_mecanica(cam_arq, mt) if incluir_mec_camp else (False, "", [])

        regras_mec = None
        if usar_mecanica_ia:
            _, _, imgs_para_ia = extrair_imagens_mecanica(cam_arq, mt)
            regras_mec = obter_regras_mecanica(imgs_para_ia)

        df_vend_bruto = filtrar_base_para_totais(df_enr, apenas_vendedores=apenas_vendedores_total)
        pacotes.append({
            "titulo": nome_camp,
            "df_formatado": df_tab_fmt,
            "df_bruto_vendedores": filtrar_base_para_totais(df_calc_insight, apenas_vendedores=apenas_vendedores_total),
            "df_completo": df_calc_insight,
            "gatilho": ler_meta_distribuidora(cam_arq, mt),
            "regra": _obter_regra_campanha(nome_camp),
            "df_ranking": df_ranking_camp,
            "regras_mecanica": regras_mec,
            # data da última atualização do arquivo: o ritmo só muda quando o arquivo muda
            "data_base": data_base_campanha(nome_camp, date.fromtimestamp(mt)),
            "premiar_gestores": bool(_carregar_config_campanhas()["campanhas"].get(nome_camp, {}).get("premiar_gestores")),
            "_premia": _premia_da_campanha(nome_camp),
            "_unidade": (_carregar_config_campanhas()["campanhas"].get(nome_camp) or {}).get("unidade", ""),
            "cols_num": cols_num,
            "cor_fundo": cor_camp,
            "cor_texto": cor_tx_camp,
            "regras": "",
            "imagens_mecanica": imgs_mec,
            "qtd_registros": len(df_vend_bruto),
            "alerta_estrutura": alerta_estrutura,
            "equipes_restritas": eqs_restritas if papel == "GERENTE" else [],
        })

    if not pacotes:
        return None

    # 1. Gera os insights padronizados
    insights = (
        gerar_insights_destinatario(papel, destinatario["nome"], pacotes, config_insights=config_insights,
                                    modelo=modelo_insight)
        if incluir_insights
        else []
    )

    # 2. Se houver token em `CONFIG_TOKENS_IA` e o destinatário for GERENTE ou SUPERVISOR,
    #    gera/aprimora os insights exclusivamente a partir dos dados do arquivo gerado
    if usar_ia and incluir_insights and insights and papel in ("GERENTE", "SUPERVISOR"):
        insights = aprimorar_insights_com_ia_arquivo_gerado(
            papel=papel,
            nome_pessoa=destinatario["nome"],
            pacotes_arquivo_gerado=pacotes,
            insights_padronizados=insights,
            config_insights=config_insights,
            modelo=modelo_insight,
            nivel_ia=nivel_ia,
        )

    incluir_tabela_corpo = formato_anexo == "Tabela direto no corpo (sem anexo)"
    cor_principal = pacotes[0]["cor_fundo"] if len(pacotes) == 1 else "#1F36C7"

    corpo_html = montar_corpo_email_html(
        destinatario_info=destinatario,
        mensagem_usuario=mensagem_base,
        insights_lista=insights,
        pacotes_pessoa=pacotes,
        incluir_tabelas_no_corpo=incluir_tabela_corpo,
        cor_tema=cor_principal,
    )

    nome_pessoa_limpo = extrair_nome_pessoa_limpo(destinatario["nome"])
    if papel == "GERENTE":
        escopo_titulo = f"Regional {ger_dest}"
        filtro_resumo = f"Gerência: {ger_dest}"
    elif papel == "SUPERVISOR":
        escopo_titulo = f"Equipe {eq_dest}"
        filtro_resumo = f"Gerência: {ger_dest} | Equipe: {eq_dest}"
    else:
        escopo_titulo = nome_pessoa_limpo
        filtro_resumo = f"Vendedor: {nome_pessoa_limpo} (Cód. {cod_dest})"

    data_str = datetime.now().strftime("%d-%m-%Y")
    nome_limpo = re.sub(r"[^\w\-]+", "_", escopo_titulo)

    bytes_anexo = None
    nome_anexo = ""
    mime_anexo = ""

    if formato_anexo == "PDF Anexo":
        bytes_anexo = gerar_pdf_consolidado(
            pacotes_campanhas=pacotes,
            titulo_geral=f"Campanhas Trade - {escopo_titulo}",
            filtros_resumo=filtro_resumo,
            incluir_capa=(len(pacotes) > 1),
        )
        nome_anexo = f"Campanhas_{nome_limpo}_{data_str}.pdf"
        mime_anexo = "application/pdf"
    elif formato_anexo == "PowerPoint (PPT) Anexo":
        bytes_anexo = gerar_pptx_consolidado(
            pacotes_campanhas=pacotes,
            titulo_geral=f"Campanhas Trade - {escopo_titulo}",
            filtros_resumo=filtro_resumo,
            incluir_capa=(len(pacotes) > 1),
        )
        nome_anexo = f"Campanhas_{nome_limpo}_{data_str}.pptx"
        mime_anexo = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

    assunto = (
        f"Atualização Campanhas Trade ({datetime.now().strftime('%d/%m')}) — "
        f"{escopo_titulo} ({len(pacotes)} campanha{'s' if len(pacotes) > 1 else ''})"
    )

    return {
        "destinatario": destinatario,
        "assunto": assunto,
        "corpo_html": corpo_html,
        "bytes_anexo": bytes_anexo,
        "nome_anexo": nome_anexo,
        "mime_anexo": mime_anexo,
        "qtd_campanhas": len(pacotes),
    }

def disparar_via_outlook(lista_pacotes_email, modo_envio="rascunho"):
    if not OUTLOOK_DISPONIVEL:
        return 0, ["Biblioteca 'pywin32' não instalada. Execute: pip install pywin32"]

    pythoncom.CoInitialize()
    enviados = 0
    erros = []

    try:
        outlook = win32.Dispatch("Outlook.Application")
        os.makedirs(PASTA_APPDATA, exist_ok=True)

        for item in lista_pacotes_email:
            try:
                mail = outlook.CreateItem(0)
                mail.To = item["destinatario"]["email"]
                mail.Subject = item["assunto"]
                mail.HTMLBody = item["corpo_html"]

                if item["bytes_anexo"] and item["nome_anexo"]:
                    caminho_temp = os.path.join(PASTA_APPDATA, item["nome_anexo"])
                    with open(caminho_temp, "wb") as f_tmp:
                        f_tmp.write(item["bytes_anexo"])
                    mail.Attachments.Add(caminho_temp)

                if modo_envio == "enviar":
                    mail.Send()
                else:
                    mail.Display()
                enviados += 1
            except Exception as e_item:
                erros.append(f"{item['destinatario']['nome']}: {e_item}")
    except Exception as e_app:
        erros.append(f"Não foi possível conectar ao Outlook local: {e_app}")
    finally:
        pythoncom.CoUninitialize()

    return enviados, erros

# ==============================================================================
# GRID INTERATIVO (AG-GRID) COM LINHA DE TOTAL FIXA NO RODAPÉ
# ==============================================================================
def js_formatter(tipo):
    if tipo == "pct":
        corpo = "return (v*100).toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2}) + '%';"
    elif tipo == "moeda":
        corpo = "return 'R$ ' + v.toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});"
    elif tipo == "int":
        corpo = "return v.toLocaleString('pt-BR',{maximumFractionDigits:0});"
    else:
        corpo = "return v.toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});"
    return JsCode(
        "function(p){ var v = p.value; "
        "if (v === null || v === undefined || typeof v !== 'number' || isNaN(v)) return ''; "
        + corpo + " }"
    )

def renderizar_grid_com_total_fixo(df_dados, linha_total, colunas_numericas, df_base_inferencia,
                                   cor_fundo, cor_texto, chave):
    df_grid = df_dados.copy()
    for col in colunas_numericas:
        df_grid[col] = extrair_serie_numerica(df_grid[col])

    total_row = {}
    for k, v in linha_total.items():
        if isinstance(v, float) and pd.isna(v): total_row[k] = None
        else: total_row[k] = v

    ALTURA_LINHA = 35
    ALTURA_CABECALHO = 40

    gb = GridOptionsBuilder.from_dataframe(df_grid)
    
    gb.configure_default_column(
        sortable=True, 
        resizable=True,
        filter="agTextColumnFilter",
        minWidth=120,
        wrapHeaderText=True,
        autoHeaderHeight=True
    )

    for col in colunas_numericas:
        t = tipo_coluna(col, extrair_serie_numerica(df_base_inferencia[col]))
        gb.configure_column(
            col,
            type=["numericColumn"],
            valueFormatter=js_formatter(t),
            filter="agNumberColumnFilter",
        )

    gb.configure_grid_options(
        pinnedBottomRowData=[total_row],
        suppressFieldDotNotation=True,
        rowHeight=ALTURA_LINHA,
        headerHeight=ALTURA_CABECALHO,
    )
    opcoes = gb.build()

    opcoes["getRowStyle"] = JsCode(
        f"""
        function(params) {{
            if (params.node.rowPinned) {{
                return {{'background-color': '{cor_fundo}', 'color': '{cor_texto}', 'font-weight': 'bold'}};
            }}
        }}
        """
    )

    altura = ALTURA_CABECALHO + ALTURA_LINHA * (len(df_grid) + 1) + 6
    altura = min(600, altura)
    return AgGrid(
        df_grid,
        gridOptions=opcoes,
        height=altura,
        theme="streamlit",
        allow_unsafe_jscode=True,
        fit_columns_on_grid_load=True,
        update_mode=GridUpdateMode.MODEL_CHANGED,
        key=chave,
    )

# ==============================================================================
# HELPER DE MICRO-COPY CONTEXTUAL E MAPEAMENTO DE COLUNAS POR CAMPANHA
# ==============================================================================
def renderizar_dica_contextual(texto_html, destaque_verde=False):
    borda = "#16a34a" if destaque_verde else "#94a3b8"
    fundo = "#f0fdf4" if destaque_verde else "#f8fafc"
    cor = "#166534" if destaque_verde else "#475569"
    st.markdown(
        f"""
        <div style="margin-top:-8px; margin-bottom:10px; padding:7px 11px;
                    background:{fundo}; border-left:3px solid {borda};
                    border-radius:0 6px 6px 0; font-size:12.5px; color:{cor};">
            {texto_html}
        </div>
        """,
        unsafe_allow_html=True,
    )

def mapear_metricas_por_campanha(campanhas_escolhidas, todos_arquivos, df_banco):
    todas_unicas = []
    mapa_por_camp = {}
    tipos_colunas = {}
    for nome_camp in campanhas_escolhidas:
        cam_arq = todos_arquivos.get(nome_camp)
        if not cam_arq or not os.path.exists(cam_arq):
            mapa_por_camp[nome_camp] = []
            continue
        df_res, _, _, err = ler_campanha_dinamica(cam_arq, os.path.getmtime(cam_arq))
        if err or df_res.empty:
            mapa_por_camp[nome_camp] = []
            continue
        df_enr, anc = enriquecer_com_banco(df_res, df_banco, nome_camp)
        cols_m = []
        for c in df_enr.columns:
            if c not in anc and extrair_serie_numerica(df_enr[c]).notna().any():
                cols_m.append(c)
                if c not in tipos_colunas:
                    tipos_colunas[c] = tipo_coluna(c, df_enr[c])
                if c not in todas_unicas:
                    todas_unicas.append(c)
        mapa_por_camp[nome_camp] = cols_m
    return todas_unicas, mapa_por_camp, tipos_colunas

def renderizar_seletor_zerados_com_excecoes(
    campanhas_escolhidas,
    todos_arquivos,
    df_banco,
    chave_chk,
    chave_sel,
    prefixo_exc,
    habito_zero=None,
    chave_init_zero=None,
    label_checkbox="Ocultar vendedores zerados",
):
    OPCAO_ULTIMA_COL = OPCAO_ULTIMA_COL_ZERADOS

    if habito_zero is not None and chave_init_zero and not st.session_state.get(chave_init_zero, False):
        st.session_state[chave_chk] = habito_zero[0]
        if habito_zero[1]:
            st.session_state[chave_sel] = habito_zero[1]
        st.session_state[chave_init_zero] = True

    c_chk, c_sel = st.columns([1.6, 2.2], vertical_alignment="center")
    with c_chk:
        ocultar_zerados = st.checkbox(label_checkbox, value=False, key=chave_chk)

    col_principal = OPCAO_ULTIMA_COL
    overrides_por_camp = {}

    if ocultar_zerados:
        metricas_disp, mapa_metricas, _ = mapear_metricas_por_campanha(
            campanhas_escolhidas, todos_arquivos, df_banco
        )
        with c_sel:
            opcoes_zero = [OPCAO_ULTIMA_COL] + metricas_disp
            if st.session_state.get(chave_sel) not in opcoes_zero:
                st.session_state[chave_sel] = OPCAO_ULTIMA_COL

            col_principal = st.selectbox(
                "Coluna principal para zerar:",
                options=opcoes_zero,
                key=chave_sel,
                label_visibility="collapsed",
                help="Escolha qual coluna será verificada para ocultar vendedores zerados.",
            )

        if col_principal != OPCAO_ULTIMA_COL and campanhas_escolhidas:
            camps_sem_col = [
                c for c in campanhas_escolhidas
                if mapa_metricas.get(c) and col_principal not in mapa_metricas[c]
            ]

            if camps_sem_col:
                with st.container(border=True):
                    st.markdown(
                        f"**Ajuste exclusivo para campanhas sem a coluna `{col_principal}`:**"
                    )
                    st.caption(
                        "Escolha abaixo qual coluna própria cada planilha deve usar para ocultar zerados "
                        "(reaproveita automaticamente se outras também tiverem a opção escolhida):"
                    )

                    col_propagada = None
                    for camp_exc in camps_sem_col:
                        cols_proprias = mapa_metricas.get(camp_exc, [])
                        opcoes_exc = ["(Não ocultar zerados nesta campanha)", OPCAO_ULTIMA_COL] + cols_proprias
                        chave_exc = f"{prefixo_exc}_{normalizar_texto(camp_exc)}"

                        if chave_exc not in st.session_state:
                            if col_propagada and col_propagada in cols_proprias:
                                st.session_state[chave_exc] = col_propagada
                            else:
                                st.session_state[chave_exc] = cols_proprias[-1]

                        c_nome, c_opt = st.columns([2.2, 2.3], vertical_alignment="center")
                        with c_nome:
                            st.markdown(f"**{camp_exc}**")
                        with c_opt:
                            escolha_exc = st.selectbox(
                                f"Coluna zerados {camp_exc}:",
                                options=opcoes_exc,
                                key=chave_exc,
                                label_visibility="collapsed",
                            )
                        overrides_por_camp[camp_exc] = escolha_exc
                        if escolha_exc in cols_proprias:
                            col_propagada = escolha_exc

    return ocultar_zerados, col_principal, overrides_por_camp

# ==============================================================================
# CONFIGURAÇÃO CENTRAL DE CAMPANHAS (⚙️) — PADRÃO DO E-MAIL E DO PDF/PPT
# - Arquivo próprio em %APPDATA% (não é limpo na virada do mês).
# - Campanha nova: herda a configuração da campanha anterior de nome mais
#   parecido (nome sem mês/ano). Sem parecida: sugestão pela matriz de
#   indústrias + regras fixadas antigas. Herdadas/sugeridas ficam "a revisar".
# ==============================================================================
ARQUIVO_CONFIG_CAMPANHAS = os.path.join(PASTA_APPDATA, "config_campanhas_trade.json")
OPCAO_ULTIMA_COL_ZERADOS = "(Linha sem nenhum valor)"
PREMIA_POR = {"vendedor": "Por vendedor (meta individual)", "total": "Pelo total (meta da equipe/empresa)"}
CORTE_VEND_NO_RITMO = (70.0, 40.0)  # % dos vendedores com meta no ritmo: >=70 verde, >=40 amarelo, abaixo vermelho
LIMITE_CONCENTRACAO = 50.0  # um vendedor com mais disso do realizado -> alerta
OPCAO_ZERADOS_ANTIGA = "(Última coluna métrica de cada campanha)"  # padrão antigo: migrado para "linha sem valor"


def _mascara_nao_zerado(df, regra, cols_num):
    """True para as linhas que ficam. Padrão: esconde só quem está zerado em TODAS as colunas numéricas."""
    if df is None or df.empty:
        return pd.Series([], dtype=bool)
    if regra in cols_num and regra in df.columns:
        return extrair_serie_numerica(df[regra]).fillna(0.0) != 0.0
    cols = [c for c in cols_num if c in df.columns]
    if not cols:
        return pd.Series([True] * len(df), index=df.index)
    mat = pd.concat([extrair_serie_numerica(df[c]).fillna(0.0) for c in cols], axis=1)
    return (mat != 0.0).any(axis=1)
OPCAO_NAO_OCULTAR_CONFIG = "(Config: não ocultar)"
LIMIAR_HERANCA_NOME = 0.80
MESES_PT = [
    "JANEIRO", "FEVEREIRO", "MARCO", "ABRIL", "MAIO", "JUNHO", "JULHO",
    "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
]


def _carregar_config_campanhas():
    try:
        with open(ARQUIVO_CONFIG_CAMPANHAS, "r", encoding="utf-8") as f:
            dados = json.load(f)
        if not isinstance(dados, dict):
            raise ValueError
    except Exception:
        dados = {}
    if not isinstance(dados.get("campanhas"), dict):
        dados["campanhas"] = {}
    return dados


def _salvar_config_campanhas(dados):
    try:
        os.makedirs(PASTA_APPDATA, exist_ok=True)
        tmp = ARQUIVO_CONFIG_CAMPANHAS + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=2)
        os.replace(tmp, ARQUIVO_CONFIG_CAMPANHAS)
    except Exception as e_cfg:
        st.error(f"Não foi possível salvar a configuração de campanhas: {e_cfg}")


def _nome_base_campanha(nome):
    n = normalizar_texto(nome)
    n = re.sub(r"\b(CAMPANHA|" + "|".join(MESES_PT) + r"|20\d\d)\b", " ", n)
    n = re.sub(r"[^A-Z0-9 ]", " ", n)
    n = re.sub(r"\b(E|DE|DO|DA)\b", " ", n)
    return re.sub(r"\s+", " ", n).strip()


def _listar_gerencias_banco(df_banco):
    if df_banco is None or df_banco.empty or "GERENCIA_MASTER" not in df_banco.columns:
        return []
    return sorted([g for g in df_banco["GERENCIA_MASTER"].dropna().astype(str).str.strip().unique() if g and g != "-"])


def _equipes_da_gerencia_banco(df_banco, gerencia):
    if df_banco is None or df_banco.empty or "GERENCIA_MASTER" not in df_banco.columns or "EQUIPE_MASTER" not in df_banco.columns:
        return []
    sub = df_banco[df_banco["GERENCIA_MASTER"].fillna("").astype(str).str.strip() == gerencia]
    return sorted([e for e in sub["EQUIPE_MASTER"].dropna().astype(str).str.strip().unique() if e and e != "-"])


def _config_padrao_vazia():
    return {
        "gerencias": [],
        "equipes_por_gerencia": {},
        "insight": {"modo": MODOS_INSIGHT[0], "col_a": "", "col_b": "", "indicadores": {}},
        "ocultar_zerados": False,
        "col_zerados": OPCAO_ULTIMA_COL_ZERADOS,
        "incluir_mecanica": True,
        "modelo_padrao": "parcial",
        "premiar_gestores": False,
        "somar_gestores": False,
        "premia_por": "vendedor",
        "vigencia": {},
        "unidade": "",
        "regra": None,
        "origem": "",
        "revisar": True,
        "atualizado_em": "",
    }


def _normalizar_config(cfg):
    base = _config_padrao_vazia()
    if isinstance(cfg, dict):
        base.update({k: v for k, v in cfg.items() if k in base})
    base["gerencias"] = [str(g) for g in (base.get("gerencias") or [])]
    base["equipes_por_gerencia"] = {
        str(g): [str(e) for e in (eqs or [])]
        for g, eqs in (base.get("equipes_por_gerencia") or {}).items()
        if eqs
    }
    ins = base.get("insight") if isinstance(base.get("insight"), dict) else {}
    modo = ins.get("modo") if ins.get("modo") in MODOS_INSIGHT else MODOS_INSIGHT[0]
    ind_bruto = ins.get("indicadores") if isinstance(ins.get("indicadores"), dict) else {}
    ind_norm = {}
    if ind_bruto:
        ind_norm = {
            "selecionados": [str(x) for x in (ind_bruto.get("selecionados") or [])],
            "principal": str(ind_bruto.get("principal") or ""),
            "regra": ind_bruto.get("regra") if ind_bruto.get("regra") in REGRAS_GANHO else "todos",
            "manual": [
                {"nome": str(m.get("nome") or ""), "meta": str(m.get("meta") or ""), "real": str(m.get("real") or "")}
                for m in (ind_bruto.get("manual") or [])
                if isinstance(m, dict) and m.get("meta") and m.get("real")
            ],
        }
    base["insight"] = {"modo": modo, "col_a": str(ins.get("col_a") or ""), "col_b": str(ins.get("col_b") or ""),
                       "indicadores": ind_norm}
    base["ocultar_zerados"] = bool(base.get("ocultar_zerados"))
    base["col_zerados"] = str(base.get("col_zerados") or OPCAO_ULTIMA_COL_ZERADOS)
    if base["col_zerados"] == OPCAO_ZERADOS_ANTIGA:
        base["col_zerados"] = OPCAO_ULTIMA_COL_ZERADOS
    base["incluir_mecanica"] = bool(base.get("incluir_mecanica", True))
    base["modelo_padrao"] = base.get("modelo_padrao") if base.get("modelo_padrao") in MODELOS_INSIGHT_EMAIL else "parcial"
    base["premiar_gestores"] = bool(base.get("premiar_gestores"))
    base["somar_gestores"] = bool(base.get("somar_gestores", False))
    base["premia_por"] = base.get("premia_por") if base.get("premia_por") in PREMIA_POR else "vendedor"
    base["regra"] = _normalizar_regra(base.get("regra"))
    base["unidade"] = str(base.get("unidade") or "").strip()[:25]
    vig = base.get("vigencia") if isinstance(base.get("vigencia"), dict) else {}
    ini_v, fim_v = _data_iso(vig.get("inicio")), _data_iso(vig.get("fim"))
    base["vigencia"] = ({"inicio": ini_v.isoformat(), "fim": fim_v.isoformat(),
                         "origem": vig.get("origem") if vig.get("origem") in ("manual", "ia") else "manual"}
                        if ini_v and fim_v and ini_v <= fim_v else {})
    base["revisar"] = bool(base.get("revisar"))
    return base


def _config_campanha_sugerida(nome_camp, gerencias_disponiveis):
    """Primeira sugestão: matriz GERENCIAS_POR_INDUSTRIA + regras 'Fixar como padrão' antigas."""
    cfg = _config_padrao_vazia()
    _, gers = sugerir_gerencias_por_campanha(nome_camp, gerencias_disponiveis)
    gers = list(gers)
    eqs = {}
    try:
        regras_perm = carregar_preferencias_appdata().get("regras_permanentes", {})
    except Exception:
        regras_perm = {}
    for chave_ger, regras in regras_perm.items():
        if not isinstance(regras, dict):
            continue
        ger_real = next((g for g in gerencias_disponiveis if normalizar_texto(g) == chave_ger), None)
        if not ger_real:
            continue
        for ctx in ("email", "pdf"):
            r = regras.get(ctx) or {}
            if nome_camp in (r.get("campanhas") or []):
                gers.append(ger_real)
                e = (r.get("equipes_por_campanha") or {}).get(nome_camp)
                if e:
                    eqs[ger_real] = sorted(set(e))
    cfg["gerencias"] = sorted(set(gers))
    cfg["equipes_por_gerencia"] = eqs
    cfg["origem"] = "sugestão automática"
    cfg["revisar"] = True
    cfg["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    return cfg


def _herdar_config(nome_camp, configs_existentes):
    """Copia a configuração da campanha de nome-base mais parecido (ex.: mês anterior)."""
    base_nova = _nome_base_campanha(nome_camp)
    if not base_nova:
        return None
    melhor, melhor_score, melhor_data = None, 0.0, ""
    for outro, cfg in configs_existentes.items():
        if outro == nome_camp or not isinstance(cfg, dict):
            continue
        score = difflib.SequenceMatcher(None, base_nova, _nome_base_campanha(outro)).ratio()
        data_cfg = str(cfg.get("atualizado_em", ""))
        if score > melhor_score or (abs(score - melhor_score) < 1e-9 and data_cfg > melhor_data):
            melhor, melhor_score, melhor_data = outro, score, data_cfg
    if not melhor or melhor_score < LIMIAR_HERANCA_NOME:
        return None
    herdada = _normalizar_config(configs_existentes[melhor])
    herdada["origem"] = f"herdada de '{melhor}'"
    herdada["revisar"] = True
    herdada["atualizado_em"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    return herdada


def obter_configs_campanhas(lista_campanhas, gerencias_disponiveis):
    """Configuração de cada campanha; cria (herdada/sugerida) as que ainda não existem."""
    dados = _carregar_config_campanhas()
    camps = dados["campanhas"]
    mudou = False
    resultado = {}
    for nome in lista_campanhas:
        cfg = camps.get(nome)
        if not isinstance(cfg, dict):
            cfg = _herdar_config(nome, dict(camps)) or _config_campanha_sugerida(nome, gerencias_disponiveis)
            camps[nome] = cfg
            mudou = True
        resultado[nome] = _normalizar_config(cfg)
    if mudou:
        _salvar_config_campanhas(dados)
    return resultado


def salvar_config_campanha(nome_camp, cfg):
    dados = _carregar_config_campanhas()
    dados["campanhas"][nome_camp] = _normalizar_config(cfg)
    _salvar_config_campanhas(dados)


def _aplicar_config_nos_widgets(k, cfg, gerencias, cols_camp, df_banco):
    for chave in [x for x in list(st.session_state.keys()) if str(x).startswith(f"{k}_")]:
        del st.session_state[chave]
    cfg = _normalizar_config(cfg)
    gers = [g for g in cfg["gerencias"] if g in gerencias]
    st.session_state[f"{k}_gers"] = gers
    for g in gers:
        opts = _equipes_da_gerencia_banco(df_banco, g)
        st.session_state[f"{k}_eq_{normalizar_texto(g)}"] = [e for e in cfg["equipes_por_gerencia"].get(g, []) if e in opts]
    ins = cfg["insight"]
    st.session_state[f"{k}_modo"] = ins["modo"]
    if cols_camp:
        col_a = ins["col_a"] if ins["col_a"] in cols_camp else cols_camp[-1]
        st.session_state[f"{k}_a"] = col_a
        ops_b = [c for c in cols_camp if c != col_a]
        if ops_b:
            st.session_state[f"{k}_b"] = ins["col_b"] if ins["col_b"] in ops_b else ops_b[0]
    ind_cfg = ins.get("indicadores") or {}
    if ind_cfg.get("selecionados"):
        st.session_state[f"{k}_inds"] = list(ind_cfg["selecionados"])
    if ind_cfg.get("principal"):
        st.session_state[f"{k}_princ"] = ind_cfg["principal"]
    st.session_state[f"{k}_regra"] = ind_cfg.get("regra") if ind_cfg.get("regra") in REGRAS_GANHO else "todos"
    for i_m, m in enumerate((ind_cfg.get("manual") or [])[:3]):
        st.session_state[f"{k}_man{i_m}_nome"] = m.get("nome", "")
        st.session_state[f"{k}_man{i_m}_meta"] = m.get("meta", "") if m.get("meta") in cols_camp else ""
        st.session_state[f"{k}_man{i_m}_real"] = m.get("real", "") if m.get("real") in cols_camp else ""
    st.session_state[f"{k}_oz"] = cfg["ocultar_zerados"]
    opcoes_z = [OPCAO_ULTIMA_COL_ZERADOS] + list(cols_camp)
    st.session_state[f"{k}_cz"] = cfg["col_zerados"] if cfg["col_zerados"] in opcoes_z else OPCAO_ULTIMA_COL_ZERADOS
    st.session_state[f"{k}_mec"] = cfg["incluir_mecanica"]
    st.session_state[f"{k}_modelo"] = cfg["modelo_padrao"]
    st.session_state[f"{k}_premg"] = cfg["premiar_gestores"]
    st.session_state[f"{k}_somag"] = cfg["somar_gestores"]
    st.session_state[f"{k}_premia"] = cfg["premia_por"]
    st.session_state[f"{k}_unid"] = cfg.get("unidade", "")
    vig = cfg.get("vigencia") or {}
    st.session_state[f"{k}_vig_auto"] = not vig
    if vig:
        st.session_state[f"{k}_vig_ini"] = _data_iso(vig["inicio"])
        st.session_state[f"{k}_vig_fim"] = _data_iso(vig["fim"])
        st.session_state[f"{k}_vig_origem"] = vig.get("origem", "manual")
    else:
        for suf in ("ini", "fim", "origem"):
            st.session_state.pop(f"{k}_vig_{suf}", None)
    _regra_para_widgets(k, cfg.get("regra"), cols_camp)
    st.session_state[f"{k}_init"] = True
    st.session_state[f"{k}_snap_pend"] = True  # nova base para o aviso de "alterações não salvas"


DESCRICAO_MODOS_NOVOS = {
    "Degraus (a cada N)": "Usa a regra de premiação (valor a cada N unidades e teto): degraus já pagos, quem está "
                          "perto do próximo e quem chegou no teto. Coluna principal = o que conta (se vazia, o indicador da regra).",
    "Cupons / chances de sorteio": "Total de cupons, a chance de cada gerência/equipe/vendedor no sorteio e quem está "
                                   "perto do próximo cupom. Coluna principal = coluna de cupons.",
    "Meta com extra (a cada X% acima)": "Usa a regra (meta + adicional a cada X%): quem bateu, quem já ganha extra e "
                                        "quanto falta para o próximo adicional.",
    "Pela regra de premiação": "O portal escolhe a análise pela regra confirmada na seção 5 (degraus, meta com extra, "
                               "faixas, % sobre faturamento ou ranking).",
}


def _checar_parametros_insight(cfg, cols_camp):
    """Avisos na ⚙️ quando os parâmetros salvos apontam para coluna que não existe mais ou que não serve."""
    if not cols_camp:
        return
    ins = cfg.get("insight") or {}
    avisos = []
    for rot, col in (("Coluna principal", ins.get("col_a")), ("Comparar com", ins.get("col_b"))):
        if col and col not in cols_camp:
            avisos.append(f"{rot} salva (\"{col}\") não existe mais na planilha (a coluna pode ter mudado de nome).")
    for m in (ins.get("indicadores") or {}).get("manual") or []:
        for suf, rot in (("meta", "meta"), ("real", "realizado")):
            if m.get(suf) and m[suf] not in cols_camp:
                avisos.append(f"Indicador manual: a coluna de {rot} \"{m[suf]}\" não existe mais na planilha.")
        if m.get("real") and re.search(r"PREMI|RANK", normalizar_texto(m["real"])):
            avisos.append(f"Indicador manual usa \"{m['real']}\" como realizado: prêmio/ranking é resultado, não indicador.")
    if ins.get("modo") == MODOS_INSIGHT[1] and ins.get("col_a") and re.search(r"PREMI|RANK", normalizar_texto(ins["col_a"])):
        avisos.append(f"O Comparativo está usando \"{ins['col_a']}\" como coluna principal: prêmio/ranking não é "
                      "o realizado da campanha. Troque pela coluna que conta (ex.: positivação, faturamento).")
    for a in avisos:
        st.warning("🔎 " + a)


def _descrever_insight_cfg(ins):
    modo = (ins or {}).get("modo", MODOS_INSIGHT[0])
    if modo == MODOS_INSIGHT[0]:
        return "Automático"
    txt = modo.split(" (")[0]
    if ins.get("col_a"):
        txt += f" · {ins['col_a']}"
    if modo == MODOS_INSIGHT[1] and ins.get("col_b"):
        txt += f" vs {ins['col_b']}"
    return txt


def _indicadores_da_campanha(nome_camp, arquivos, df_banco):
    cam_arq = arquivos.get(nome_camp)
    if not cam_arq or not os.path.exists(cam_arq):
        return []
    df_res, _, _, err = ler_campanha_dinamica(cam_arq, os.path.getmtime(cam_arq))
    if err or df_res.empty:
        return []
    df_enr, anc = enriquecer_com_banco(df_res, df_banco, nome_camp)
    df_v = filtrar_base_para_totais(df_enr, apenas_vendedores=True)
    cols_num = [c for c in df_enr.columns if c not in anc and extrair_serie_numerica(df_enr[c]).notna().any()]
    return detectar_indicadores(df_v if not df_v.empty else df_enr, cols_num)


def _status_cache_leitura(caminho):
    """True quando a tabela e a mecânica deste arquivo (conteúdo atual) já estão no cache em disco."""
    try:
        h = _hash_arquivo(caminho)
    except Exception:
        return False
    return all(os.path.exists(_caminho_cache_leitura(t, h)) for t in ("tab", "mec"))


def _status_cache_leitura_detalhe(caminho):
    """'ok' (pronto), 'pendente' ou 'erro' (já tentado: não é planilha de campanha válida)."""
    if _status_cache_leitura(caminho):
        return "ok"
    try:
        h = _hash_arquivo(caminho)
    except Exception:
        return "pendente"
    return "erro" if os.path.exists(_caminho_cache_leitura("err", h)) else "pendente"


def _garantir_cache_disco(caminho):
    """Grava no disco o que faltar para este arquivo, lendo direto do Excel.
    (Não usa o cache de memória do Streamlit: depois de atualizar o portal ele pode ter a leitura na memória
    sem ela estar gravada no disco na versão nova.) Devolve a mensagem de erro da tabela, se houver."""
    h = _hash_arquivo(caminho)
    erro = ""
    if not os.path.exists(_caminho_cache_leitura("tab", h)):
        res = _ler_campanha_excel(caminho)
        erro = res[3]
        if not erro:
            _gravar_cache_leitura("tab", h, res)
        else:
            _gravar_cache_leitura("err", h, erro)  # lembra o erro: não fica como "pendente" para sempre
    else:
        with open(_caminho_cache_leitura("tab", h), "rb") as f:
            erro = pickle.load(f)[3]
    if not os.path.exists(_caminho_cache_leitura("mec", h)):
        res_m = _extrair_imagens_mecanica_excel(caminho)
        _gravar_cache_leitura("mec", h, res_m if res_m is not None else (False, "", []))
    if not os.path.exists(_caminho_cache_leitura("meg", h)):
        res_g = _ler_meta_distribuidora_excel(caminho)
        _gravar_cache_leitura("meg", h, res_g if res_g is not None else [])
    return erro


def ler_campanhas_com_progresso(arquivos, nomes):
    """Lê tabela + mecânica de cada campanha (gravando o cache em disco), com barra de progresso."""
    barra = st.progress(0.0, text="Começando...")
    ok, erros = 0, []
    for i, nome in enumerate(nomes, start=1):
        barra.progress((i - 1) / max(len(nomes), 1), text=f"Lendo {nome} ({i} de {len(nomes)})...")
        cam = arquivos[nome]
        try:
            err = _garantir_cache_disco(cam)
            if err:
                erros.append(f"{nome}: {err}")
            else:
                ok += 1
        except Exception as e_l:
            erros.append(f"{nome}: {e_l}")
    barra.progress(1.0, text="Concluído.")
    msg = f"{ok} campanha(s) lidas e guardadas."
    if erros:
        msg += " Com problema: " + " | ".join(erros)
    return msg


def atualizar_todas_campanhas(arquivos):
    """Botão 'Atualizar todas': limpa os caches e já relê todas as planilhas da pasta."""
    limpar_cache_leitura()
    st.cache_data.clear()
    st.info("Atualizando as planilhas da pasta...")
    st.session_state["atualizacao_msg"] = "Planilhas atualizadas: " + ler_campanhas_com_progresso(
        arquivos, [n for n, c in arquivos.items() if c and os.path.exists(c)])
    st.rerun()


def renderizar_preparo_leitura(arquivos):
    """Bloco da ⚙️: lê de uma vez todas as campanhas que ainda não estão no cache em disco."""
    status = {n: _status_cache_leitura_detalhe(c) for n, c in arquivos.items() if c and os.path.exists(c)}
    pendentes = [n for n, st_ in status.items() if st_ == "pendente"]
    com_erro = [n for n, st_ in status.items() if st_ == "erro"]
    total = len(arquivos) - len(com_erro)
    with st.container(border=True):
        c_txt, c_btn = st.columns([3.2, 1.4], vertical_alignment="center")
        with c_txt:
            st.markdown("**⚡ Preparar campanhas**")
            if pendentes:
                st.caption(f"{total - len(pendentes)} de {total} campanha(s) já lidas e guardadas. "
                           f"Ler as {len(pendentes)} restantes agora evita a espera ao abrir cada uma "
                           "(a primeira leitura leva alguns segundos por arquivo).")
            else:
                st.caption(f"Todas as {total} campanha(s) já estão lidas e guardadas: abrem rápido. "
                           "Arquivos alterados voltam a aparecer como pendentes.")
            if com_erro:
                st.caption("⚠️ Fora da contagem (não é planilha de campanha no formato esperado): " + "; ".join(com_erro))
        with c_btn:
            clicou = st.button(f"📥 Ler {len(pendentes)} pendente(s)" if pendentes else "✅ Tudo pronto",
                               key="btn_preparar_leitura", use_container_width=True,
                               type="primary" if pendentes else "secondary", disabled=not pendentes)
        if clicou:
            st.session_state["cfg_msg"] = ler_campanhas_com_progresso(arquivos, pendentes)
            st.rerun()


_RE_GATILHO_MECANICA = re.compile(r"DISTRIBUIDORA|COLETIV|DA EMPRESA|DO DISTRIBUIDOR|DISTRIBUIDORA|"
                                  r"SELL ?OUT|GATILHO|META (GERAL|TOTAL|GLOBAL)|TOTAL DA (EMPRESA|EQUIPE)")


def _gatilho_citado_pela_ia(nome_campanha, caminho, cols):
    """Trecho da mecânica (já lida pela IA e guardada no cache) que fala de meta coletiva / da Distribuidora.
    Não chama a IA: só olha leituras que já existem."""
    try:
        mt = os.path.getmtime(caminho)
        _, _, imagens = extrair_imagens_mecanica(caminho, mt)
        texto = _texto_aba_mecanica(caminho)
        cache = _carregar_cache_ia()
        # 1) sugestão de regra (seção 5): campo próprio "gatilho_coletivo"
        chave = _hash_texto(VERSAO_PROMPT_REGRA, nome_campanha, "|".join(cols), texto,
                            *[hashlib.sha256(b).hexdigest() for b in (imagens or [])])
        item = (cache.get("regras_ia") or {}).get(chave)
        if item and str((item.get("info") or {}).get("gatilho_coletivo") or "").strip():
            return str(item["info"]["gatilho_coletivo"]).strip()
        # 2) leitura da mecânica usada nos insights de gestor
        regras = obter_regras_mecanica(imagens, permitir_chamada=False) if imagens else None
        if regras:
            partes = [str(v) for v in regras.values() if isinstance(v, str)]
            partes += [str(c) for c in (regras.get("criterios") or [])]
            for p in partes:
                if _RE_GATILHO_MECANICA.search(normalizar_texto(p)):
                    return p.strip()
    except Exception:
        return ""
    return ""


def _conferencia_meta_distribuidora(caminho, nome_campanha="", cols=None):
    """Linha de conferência na ⚙️: a aba 'Meta Distribuidora' foi encontrada e lida?"""
    if not caminho or not os.path.exists(caminho):
        return
    gats = ler_meta_distribuidora(caminho, os.path.getmtime(caminho))
    if not gats:
        trecho = _gatilho_citado_pela_ia(nome_campanha, caminho, cols or []) if nome_campanha else ""
        if trecho:
            st.warning(f"🎯 A mecânica cita uma meta da Distribuidora/coletiva (\"{trecho[:220]}\"), mas a planilha não tem "
                       "a aba \"Meta Distribuidora\". Sem a aba, o portal não mostra o gatilho no painel nem avisa gestores e "
                       "vendedores. Crie a aba com Meta e Realizado e clique em \"🔄 Atualizar planilhas → Só esta planilha\".")
        else:
            st.caption("🎯 Meta Distribuidora: esta campanha não tem a aba \"Meta Distribuidora\" (sem gatilho; valem só as metas individuais).")
        return
    if any(g.get("invalido") for g in gats):
        aba = next((g.get("aba") for g in gats if g.get("aba")), "Meta Distribuidora")
        st.warning(f"🎯 Meta Distribuidora: a aba \"{aba}\" foi encontrada, mas não achei nela um valor de meta. "
                   "Coloque um rótulo \"Meta\" (e \"Realizado\") com o número ao lado ou embaixo.")
        return
    partes = []
    for g in gats:
        rot = f"{g['indicador']}: " if g.get("indicador") else ""
        if g.get("real") is None:
            partes.append(f"{rot}meta {_fmt_num_curto(g['meta'])}, realizado vazio (o portal soma pelo ACOMP; confira)")
        else:
            partes.append(f"{rot}{_fmt_num_curto(g['real'])} de {_fmt_num_curto(g['meta'])} "
                          f"({_fmt_pct_1(g['real'] / g['meta'] * 100)})" + (" ✅" if g["real"] >= g["meta"] else ""))
    aba = gats[0].get("aba") or "Meta Distribuidora"
    st.caption(f"🎯 Meta Distribuidora: encontrada na aba **\"{aba}\"** - " + " · ".join(partes) + ".")


def _regra_para_widgets(k, regra, cols_camp):
    r = _normalizar_regra(regra)
    st.session_state[f"{k}_rg_tipo"] = r["tipo"]
    st.session_state[f"{k}_rg_ind"] = r["indicador"] if r["indicador"] in cols_camp else ""
    st.session_state[f"{k}_rg_valor"] = float(r["valor"])
    st.session_state[f"{k}_rg_degrau"] = int(r["degrau"])
    st.session_state[f"{k}_rg_teto"] = float(r["teto"])
    st.session_state[f"{k}_rg_gmin"] = float(r["gatilho_min"])
    st.session_state[f"{k}_rg_gcol"] = r["gatilho_col"] if r["gatilho_col"] in cols_camp else ""
    st.session_state[f"{k}_rg_xpct"] = float(r["extra_pct"])
    st.session_state[f"{k}_rg_xval"] = float(r["extra_valor"])
    st.session_state[f"{k}_rg_faixas"] = "; ".join(f"{_fmt_q(f['min'])}={_fmt_q(f['valor'])}" for f in r["faixas"])
    st.session_state[f"{k}_rg_fbase"] = r["faixas_base"]
    st.session_state[f"{k}_rg_fmodo"] = r["faixas_modo"]
    st.session_state[f"{k}_rg_pct"] = float(r["percentual"])
    st.session_state[f"{k}_rg_fat"] = r["col_fat"] if r["col_fat"] in cols_camp else ""
    st.session_state[f"{k}_rg_rn"] = int(r["ranking_n"])
    st.session_state[f"{k}_rg_rprem"] = "; ".join(_fmt_q(x) for x in r["ranking_premios"])
    st.session_state[f"{k}_rg_rmin"] = float(r["ranking_minimo"])
    for i_k in range(3):
        kp = r["kpis"][i_k] if i_k < len(r["kpis"]) else {}
        st.session_state[f"{k}_rg_k{i_k}_nome"] = kp.get("nome", "")
        st.session_state[f"{k}_rg_k{i_k}_meta"] = kp.get("meta", "") if kp.get("meta") in cols_camp else ""
        st.session_state[f"{k}_rg_k{i_k}_real"] = kp.get("real", "") if kp.get("real") in cols_camp else ""
        st.session_state[f"{k}_rg_k{i_k}_valor"] = float(kp.get("valor", 0.0))
        st.session_state[f"{k}_rg_k{i_k}_min"] = float(kp.get("minimo_pct", 100.0))
        st.session_state[f"{k}_rg_k{i_k}_modo"] = kp.get("modo", "meta")
        st.session_state[f"{k}_rg_k{i_k}_deg"] = int(kp.get("degrau", 1))
        st.session_state[f"{k}_rg_k{i_k}_teto"] = float(kp.get("teto", 0.0))
    st.session_state[f"{k}_rg_rgrp"] = r.get("ranking_grupo", "")
    st.session_state[f"{k}_rg_vsup"] = float(r["valor_supervisor"])
    st.session_state[f"{k}_rg_vger"] = float(r["valor_gerente"])
    st.session_state[f"{k}_rg_cges"] = r["cond_gestores"]
    st.session_state[f"{k}_rg_status"] = r["status"]
    st.session_state[f"{k}_rg_origem"] = r["origem"]
    st.session_state[f"{k}_rg_prova"] = r["prova"]


def _regra_dos_widgets(k):
    g = lambda nome, pad=None: st.session_state.get(f"{k}_rg_{nome}", pad)
    tipo = g("tipo", "planilha")
    status_ant = g("status", "sem")
    regra = {
        "tipo": tipo, "indicador": g("ind", "") or "", "valor": g("valor", 0.0), "degrau": g("degrau", 1),
        "teto": g("teto", 0.0), "gatilho_min": g("gmin", 0.0), "gatilho_col": g("gcol", "") or "",
        "extra_pct": g("xpct", 0.0), "extra_valor": g("xval", 0.0), "faixas": _parse_faixas(g("faixas", "")),
        "faixas_base": g("fbase", "pct_meta"), "faixas_modo": g("fmodo", "fixo"), "percentual": g("pct", 0.0),
        "col_fat": g("fat", "") or "", "ranking_n": g("rn", 3), "ranking_premios": _parse_lista_valores(g("rprem", "")),
        "ranking_minimo": g("rmin", 0.0),
        "valor_supervisor": g("vsup", 0.0), "valor_gerente": g("vger", 0.0), "cond_gestores": g("cges", "") or "",
        "kpis": [{"nome": g(f"k{i_k}_nome", "") or "", "meta": g(f"k{i_k}_meta", "") or "", "real": g(f"k{i_k}_real", "") or "",
                  "valor": g(f"k{i_k}_valor", 0.0), "minimo_pct": g(f"k{i_k}_min", 100.0),
                  "modo": g(f"k{i_k}_modo", "meta"), "degrau": g(f"k{i_k}_deg", 1), "teto": g(f"k{i_k}_teto", 0.0)}
                 for i_k in range(3)],
        "ranking_grupo": g("rgrp", "") or "",
        "status": "confirmada" if tipo != "planilha" else "sem",
        "origem": g("origem", "") if status_ant in ("deduzida", "sugerida_ia", "confirmada") else "manual",
        "prova": g("prova", ""),
    }
    return _normalizar_regra(regra)


def renderizar_secao_regra(k, camp, cols_camp, arquivos, df_banco, cfg_atual):
    """⚙️ seção 5: regra de premiação (blocos) + dedução pelos dados."""
    pend_camp = st.session_state.get("rgia_pendente_campanha")
    if pend_camp and pend_camp[0] == camp:
        st.session_state.pop("rgia_pendente_campanha")
        st.session_state[f"{k}_rg_pendente"] = pend_camp[1]
        st.session_state["rgia_info_esta"] = (camp, pend_camp[2])
    pendente = st.session_state.pop(f"{k}_rg_pendente", None)
    if pendente:  # sugestão escolhida no clique anterior: aplica antes de criar os campos
        _regra_para_widgets(k, pendente, cols_camp)
    with st.container(border=True):
        st.markdown("**Regra de premiação**")
        status = st.session_state.get(f"{k}_rg_status", "sem")
        origem = st.session_state.get(f"{k}_rg_origem", "")
        prova = st.session_state.get(f"{k}_rg_prova", "")
        rot_status = {"sem": "sem regra (o portal usa só o que a planilha traz)",
                      "deduzida": "deduzida dos dados — confira e clique em Salvar para confirmar",
                      "sugerida_ia": "sugerida pela IA — confira e clique em Salvar para confirmar",
                      "confirmada": "confirmada"}.get(status, status)
        st.caption(f"Situação: **{rot_status}**" + (f" · origem: {origem}" if origem else "")
                   + (f" · {prova}" if prova else "")
                   + ". Só a regra confirmada entra nos textos (vendedor sempre por fórmula, sem IA).")
        if st.session_state.get(f"{k}_rg_tipo") not in TIPOS_REGRA:
            st.session_state[f"{k}_rg_tipo"] = "planilha"
        c1, c2 = st.columns([1.6, 1.4])
        with c1:
            tipo = st.selectbox("Tipo de regra:", options=list(TIPOS_REGRA.keys()), format_func=lambda t: TIPOS_REGRA[t],
                                key=f"{k}_rg_tipo")
        opcoes_cols = [""] + list(cols_camp)
        for nome in ("ind", "gcol", "fat"):
            if st.session_state.get(f"{k}_rg_{nome}") not in opcoes_cols:
                st.session_state[f"{k}_rg_{nome}"] = ""
        with c2:
            if tipo not in ("planilha", "por_indicador"):
                st.selectbox("Indicador que conta:", options=opcoes_cols, key=f"{k}_rg_ind",
                             format_func=lambda c: c or "(automático: o realizado detectado)",
                             help="Coluna da planilha usada pela regra (positivação, caixas, realizado...).")
        for nome, pad in (("valor", 0.0), ("teto", 0.0), ("gmin", 0.0), ("xpct", 0.0), ("xval", 0.0), ("pct", 0.0), ("rmin", 0.0)):
            st.session_state.setdefault(f"{k}_rg_{nome}", pad)
        st.session_state.setdefault(f"{k}_rg_degrau", 1)
        st.session_state.setdefault(f"{k}_rg_rn", 3)
        for nome in ("faixas", "rprem"):
            st.session_state.setdefault(f"{k}_rg_{nome}", "")
        st.session_state.setdefault(f"{k}_rg_fbase", "pct_meta")
        st.session_state.setdefault(f"{k}_rg_fmodo", "fixo")
        if tipo == "unidade":
            a, b, c = st.columns(3)
            a.number_input("Valor (R$):", min_value=0.0, step=0.5, key=f"{k}_rg_valor")
            b.number_input("A cada quantas unidades:", min_value=1, step=1, key=f"{k}_rg_degrau",
                           help="1 = paga por unidade. 10 = paga o valor a cada 10 (ex.: Industria D).")
            c.number_input("Teto por vendedor (R$, 0 = sem teto):", min_value=0.0, step=10.0, key=f"{k}_rg_teto")
        elif tipo == "meta":
            a, b, c = st.columns(3)
            a.number_input("Prêmio ao bater a meta (R$):", min_value=0.0, step=10.0, key=f"{k}_rg_valor")
            b.number_input("Adicional a cada X% acima (0 = não tem):", min_value=0.0, step=1.0, key=f"{k}_rg_xpct")
            c.number_input("Valor do adicional (R$):", min_value=0.0, step=10.0, key=f"{k}_rg_xval")
        elif tipo == "faixas":
            a, b = st.columns(2)
            a.radio("Faixas por:", options=["pct_meta", "quantidade"], horizontal=True, key=f"{k}_rg_fbase",
                    format_func=lambda x: "% da meta" if x == "pct_meta" else "quantidade do indicador")
            b.radio("Valor da faixa é:", options=["fixo", "por_unidade"], horizontal=True, key=f"{k}_rg_fmodo",
                    format_func=lambda x: "fixo" if x == "fixo" else "por unidade (ex.: portal da Industria B)")
            st.text_input("Faixas (a partir de = valor), separadas por ponto e vírgula:", key=f"{k}_rg_faixas",
                          placeholder="85=100; 90=200; 100=300")
        elif tipo == "percentual":
            a, b = st.columns(2)
            a.number_input("Percentual (%):", min_value=0.0, step=0.5, key=f"{k}_rg_pct")
            b.selectbox("Coluna de faturamento:", options=opcoes_cols, key=f"{k}_rg_fat",
                        format_func=lambda c: c or "(automático)")
        elif tipo == "por_indicador":
            st.caption("Cada indicador paga a sua parte quando o vendedor bate a meta dele "
                       "(ex.: Positivação R$ 400 + Faturamento R$ 100).")
            for i_k in range(3):
                for suf in ("meta", "real"):
                    if st.session_state.get(f"{k}_rg_k{i_k}_{suf}") not in opcoes_cols:
                        st.session_state[f"{k}_rg_k{i_k}_{suf}"] = ""
                st.session_state.setdefault(f"{k}_rg_k{i_k}_valor", 0.0)
                st.session_state.setdefault(f"{k}_rg_k{i_k}_min", 100.0)
                st.session_state.setdefault(f"{k}_rg_k{i_k}_deg", 1)
                st.session_state.setdefault(f"{k}_rg_k{i_k}_teto", 0.0)
                if st.session_state.get(f"{k}_rg_k{i_k}_modo") not in ("meta", "unidade"):
                    st.session_state[f"{k}_rg_k{i_k}_modo"] = "meta"
                a, m_c, b, c = st.columns([1.3, 1.3, 1.6, 1.6], vertical_alignment="bottom")
                a.text_input(f"Indicador {i_k + 1}", key=f"{k}_rg_k{i_k}_nome", placeholder="Ex.: Positivação")
                modo_k = m_c.selectbox("Como paga", ["meta", "unidade"], key=f"{k}_rg_k{i_k}_modo",
                                       format_func=lambda x: "Ao bater a meta" if x == "meta" else "Por unidade / a cada N")
                c.selectbox("Coluna de realizado", opcoes_cols, key=f"{k}_rg_k{i_k}_real", format_func=lambda x: x or "—")
                if modo_k == "meta":
                    b.selectbox("Coluna de meta", opcoes_cols, key=f"{k}_rg_k{i_k}_meta", format_func=lambda x: x or "—")
                    d, e, _ = st.columns([1.0, 1.0, 3.8])
                    d.number_input("Valor (R$)", min_value=0.0, step=50.0, key=f"{k}_rg_k{i_k}_valor")
                    e.number_input("Bate com (% da meta)", min_value=1.0, step=5.0, key=f"{k}_rg_k{i_k}_min")
                else:
                    d, e, f_, _ = st.columns([1.0, 1.0, 1.0, 2.8])
                    d.number_input("Valor (R$)", min_value=0.0, step=10.0, key=f"{k}_rg_k{i_k}_valor")
                    e.number_input("A cada quantas", min_value=1, step=1, key=f"{k}_rg_k{i_k}_deg")
                    f_.number_input("Teto (R$, 0 = sem)", min_value=0.0, step=50.0, key=f"{k}_rg_k{i_k}_teto")
        elif tipo == "ranking":
            a, b, c = st.columns(3)
            a.number_input("Quantas colocações premiam:", min_value=1, max_value=20, step=1, key=f"{k}_rg_rn",
                           help="1 = só o melhor leva. 3 = pódio. 5 = top 5...")
            b.text_input("Prêmio por colocação (R$), em ordem:", key=f"{k}_rg_rprem", placeholder="250; 150; 100")
            c.number_input("Mínimo para concorrer (0 = sem):", min_value=0.0, step=1.0, key=f"{k}_rg_rmin")
            if st.session_state.get(f"{k}_rg_rgrp") not in ("", "GERENCIA", "EQUIPE"):
                st.session_state[f"{k}_rg_rgrp"] = ""
            st.radio("Ranking:", options=["", "GERENCIA", "EQUIPE"], horizontal=True, key=f"{k}_rg_rgrp",
                     format_func=lambda g: {"": "Geral (um pódio só)", "GERENCIA": "Um pódio por gerência",
                                            "EQUIPE": "Um pódio por equipe"}[g])
        if tipo in ("unidade", "meta", "faixas", "percentual", "por_indicador"):
            a, b = st.columns(2)
            a.number_input("Gatilho individual: mínimo para começar a ganhar (0 = sem):", min_value=0.0, step=1.0,
                           key=f"{k}_rg_gmin", help="Ex.: Industria C e Industria E liberam com 20 positivações.")
            b.selectbox("…medido na coluna:", options=opcoes_cols, key=f"{k}_rg_gcol",
                        format_func=lambda c: c or "(o mesmo indicador)")
        a, b, c = st.columns([1, 1, 2])
        a.number_input("Prêmio do supervisor (R$):", min_value=0.0, step=50.0, key=f"{k}_rg_vsup",
                       help="Só informativo para o insight do supervisor (nunca é a soma dos vendedores). 0 = não mostra.")
        b.number_input("Prêmio do gerente (R$):", min_value=0.0, step=50.0, key=f"{k}_rg_vger",
                       help="Só informativo para o insight do gerente (nunca é a soma dos vendedores). 0 = não mostra.")
        c.text_input("Condição para supervisor/gerente:", key=f"{k}_rg_cges",
                     placeholder="Ex.: equipe bater a meta; gerência positivar 200 PDVs")
        st.caption("O gatilho Distribuidora vem da aba \"Meta Distribuidora\" da planilha.")

        c_d1, c_d2 = st.columns([1.3, 3.2], vertical_alignment="center")
        with c_d1:
            deduzir = st.button("🔎 Deduzir dos dados", key=f"{k}_rg_deduzir", use_container_width=True,
                                help="Compara a coluna de prêmio da planilha com as outras e procura um padrão simples.")
        if deduzir:
            try:
                cam = arquivos.get(camp)
                df_res, _, _, err = ler_campanha_dinamica(cam, os.path.getmtime(cam))
                enr, anc = enriquecer_com_banco(df_res, df_banco, camp)
                d = filtrar_base_para_totais(_recorte_config_df(enr, cfg_atual), apenas_vendedores=True)
                cols_n = [c for c in d.columns if c not in anc and extrair_serie_numerica(d[c]).notna().any()]
                bm_d = _base_modelo({"titulo": camp, "df_bruto_vendedores": d, "df_completo": d, "cols_num": cols_n}, None)
                st.session_state[f"{k}_rg_sugestao"] = deduzir_regra(d, cols_n, bm_d)
            except Exception as e_d:
                st.session_state[f"{k}_rg_sugestao"] = (None, f"não consegui ler a planilha: {e_d}")
        sug = st.session_state.get(f"{k}_rg_sugestao")
        with c_d2:
            if sug:
                regra_s, prova_s = sug
                if regra_s:
                    st.success(f"Regra deduzida: {TIPOS_REGRA[regra_s['tipo']]} — {prova_s}.")
                else:
                    st.info(f"Não deu para deduzir: {prova_s}.")
        if sug and sug[0]:
            if st.button("Usar esta sugestão", key=f"{k}_rg_usar"):
                st.session_state[f"{k}_rg_pendente"] = dict(sug[0], status="deduzida", origem="dados", prova=sug[1])
                st.session_state.pop(f"{k}_rg_sugestao", None)
                st.rerun()
        st.caption("Para a IA sugerir a regra pela arte da mecânica, use o ✨ Assistente no topo desta campanha.")


# ------------------------------------------------------------------------------
# SUGESTÃO DA REGRA PELA MECÂNICA (IA) — preenche o formulário; quem confirma é a pessoa.
# Usa o modelo mais forte da fila, imagens em resolução maior e uma segunda passada de conferência.
# ------------------------------------------------------------------------------
VERSAO_PROMPT_REGRA = "regra-v2"
VERSAO_PROMPT_PARAMS = "par-v1"  # cache próprio dos parâmetros do insight (lidos na mesma chamada da regra)

PROMPT_REGRA_MECANICA = """Você lê a mecânica de uma campanha de incentivo de vendas da distribuidora Distribuidora (imagens da arte e, se houver, o texto da aba de mecânica) e devolve, num JSON só: (A) a REGRA DE PREMIAÇÃO DO VENDEDOR e (B) os PARÂMETROS DO INSIGHT (como o portal deve analisar a campanha para gerentes e supervisores).

Campanha: {campanha}
Data da planilha: {data_ref}
Colunas numéricas disponíveis na planilha de acompanhamento: {colunas}
Perfil das colunas (só vendedores, números agregados): 
{perfil}
Configuração atual desta campanha e da campanha anterior de nome parecido (referência, pode estar errada):
{anterior}
Texto encontrado na aba de mecânica (pode estar vazio): {texto}

(A) REGRA. Tipos possíveis (escolha UM, o que melhor descreve como o VENDEDOR ganha):
- "unidade": valor fixo por unidade/positivação/caixa/PDV. Campos: valor (R$), degrau (a cada quantas unidades paga o valor; 1 = toda unidade), teto (R$ máximo por vendedor; 0 = sem teto).
  Ex.: "R$ 5 por PDV" -> valor 5, degrau 1. "R$ 100 a cada 10 positivações, até 20" -> valor 100, degrau 10, teto 200.
- "meta": bateu a meta individual, ganha valor fixo. Campos: valor; extra_pct e extra_valor se houver adicional (ex.: +R$ 50 a cada 5% acima -> extra_pct 5, extra_valor 50). Não use gatilho_min para "bater 100% da meta": o tipo já exige isso.
- "faixas": prêmio por faixa. Campos: faixas [{{"min": x, "valor": y}}], faixas_base ("pct_meta" ou "quantidade"), faixas_modo ("fixo" ou "por_unidade").
- "percentual": % sobre o faturamento. Campo: percentual (ex.: 3 para 3%), col_fat (coluna de faturamento, se existir na lista).
- "ranking": só as melhores colocações ganham. Campos: ranking_n, ranking_premios (lista em ordem, R$), ranking_minimo (0 se não houver), ranking_grupo ("GERENCIA" ou "EQUIPE" quando cada gerência/equipe tem o seu pódio; "" se for um pódio geral).
- "por_indicador": MAIS DE UMA forma de ganhar e cada uma paga a sua parte. Campo: kpis, lista com colunas EXATAS da lista. Cada item: {{"nome", "modo": "meta" (paga "valor" ao bater a meta da coluna "meta") ou "unidade" (paga "valor" a cada "degrau" unidades da coluna "real", até "teto"), "meta", "real", "valor", "degrau", "teto"}}. Ex.: "R$ 400 por positivação + R$ 100 por faturamento" (dois itens modo meta); "R$ 100 a cada 10 positivações até R$ 200 + R$ 10 por lançamento" (dois itens modo unidade).
- "planilha": quando não dá para enquadrar (sorteio, pontos de plataforma externa, avaliação subjetiva) ou a arte não deixa claro.
Campos comuns: indicador (nome EXATO de uma coluna da lista, ou ""), gatilho_min e gatilho_col (mínimo INDIVIDUAL para começar a ganhar; 0 se não houver), valor_supervisor e valor_gerente (R$ que a mecânica paga a esses cargos; 0 se não disser), cond_gestores (condição curta para supervisor/gerente ganharem).
Regras da parte A:
1. Use somente o que está escrito na mecânica. Não invente valores; se não estiver claro, deixe 0 e explique em "duvidas".
2. Condições de contagem (ex.: "venda com 6 unidades ou mais") NÃO entram nos campos: descreva em "condicoes" (a planilha já conta).
3. Gatilho da Distribuidora/coletivo (meta total da empresa ou da equipe) NÃO entra nos campos: descreva em "gatilho_coletivo".
4. Se houver mais de uma forma de ganhar, escolha a principal e descreva o resto em "duvidas".

(B) PARÂMETROS DO INSIGHT, no objeto "parametros":
- "analise": uma destas chaves:
  "regra" = o insight segue a regra de premiação (use quando a regra da parte A for unidade com degrau, meta com extra, ranking ou faixas);
  "comparativo" = realizado x meta individual (bateu, levou); "acumulado" = soma de uma coluna (faturamento, % sobre venda, volume);
  "ranking" = melhores colocados; "faixas" = funil por % de atingimento; "degraus" = a cada N unidades paga R$;
  "cupons" = sorteio por cupons/chances; "meta_extra" = meta + adicional a cada X% acima; "auto" = deixar o portal decidir.
- "col_principal" e "col_comparar": colunas EXATAS da lista para a análise (comparativo: realizado e meta; acumulado/cupons/degraus: a coluna que conta).
- "par_meta" e "par_real": a coluna de META individual e a de REALIZADO do indicador principal. Nunca use coluna de prêmio, de % ou de ranking como realizado. "" se não houver meta individual.
- "criterios": quando a mecânica exige bater MAIS de um indicador (ex.: meta financeira + cobertura), lista [{{"nome": "", "meta": col, "real": col}}] com todos eles; senão [].
- "col_zerados": coluna que indica quem participa de fato (normalmente a meta); "" = linha sem nenhum valor.
- "premia_por": "vendedor" (cada um ganha pela própria meta/resultado) ou "total" (o prêmio depende do total da empresa/equipe).
- "vig_inicio" e "vig_fim": período de validade da ação no formato AAAA-MM-DD (use o ano da data da planilha; mês anterior ao da planilha pode ser do ano anterior). "" se a mecânica não disser.
- "unidade": palavra curta do que o indicador conta (ex.: "positivações", "PDVs", "cupons", "caixas", "R$"). "" se não souber.
- "motivos": objeto com uma frase curta por campo preenchido explicando o porquê (ex.: {{"analise": "paga R$ 100 a cada 10 positivações"}}).
Use o perfil das colunas: coluna com quase tudo zero não serve de realizado; coluna de % costuma vir como fração (1,1 = 110%); coluna de prêmio (PREMIAÇÃO) é resultado, não indicador.

Responda SOMENTE com JSON:
{{"tipo": "...", "indicador": "", "valor": 0, "degrau": 1, "teto": 0, "extra_pct": 0, "extra_valor": 0,
  "faixas": [], "faixas_base": "pct_meta", "faixas_modo": "fixo", "percentual": 0, "col_fat": "",
  "ranking_n": 3, "ranking_premios": [], "ranking_minimo": 0, "gatilho_min": 0, "gatilho_col": "",
  "valor_supervisor": 0, "valor_gerente": 0, "cond_gestores": "", "kpis": [],
  "resumo": "frase curta de como o vendedor ganha", "condicoes": "", "gatilho_coletivo": "", "outros_cargos": "",
  "duvidas": "", "confianca": "alta|media|baixa",
  "parametros": {{"analise": "", "col_principal": "", "col_comparar": "", "par_meta": "", "par_real": "", "criterios": [],
                  "col_zerados": "", "premia_por": "vendedor", "vig_inicio": "", "vig_fim": "", "unidade": "", "motivos": {{}}}}}}"""

PROMPT_CONFERENCIA_REGRA = """Confira a leitura abaixo contra a mecânica (imagens e texto) da campanha "{campanha}".
Colunas disponíveis: {colunas}
Texto da aba de mecânica: {texto}

LEITURA A CONFERIR:
{leitura}

Verifique tipo, valores, degrau, teto, faixas, colocações, gatilho individual, valores de supervisor/gerente, colunas indicadas e o período (vig_inicio/vig_fim) dentro de "parametros". Corrija o que estiver errado ou inventado (valor que não aparece na mecânica vira 0 e vai para "duvidas"). Ajuste "confianca": "alta" só se todos os números estiverem explícitos na mecânica.
Responda SOMENTE com o JSON final, no mesmo formato, e acrescente o campo "correcoes" (texto curto com o que mudou, ou "" se nada mudou)."""


def _texto_aba_mecanica(caminho):
    """Texto das células da aba de mecânica (quando a arte vem em texto)."""
    try:
        xls = pd.ExcelFile(caminho)
        aba = next((s for s in xls.sheet_names if "MECAN" in normalizar_texto(s) or "REGUL" in normalizar_texto(s)), None)
        if not aba:
            return ""
        bruto = pd.read_excel(caminho, sheet_name=aba, header=None)
        txt = " | ".join(str(v).strip() for v in bruto.values.ravel() if isinstance(v, str) and str(v).strip())
        return txt[:4000]
    except Exception:
        return ""


def _descrever_regra(regra):
    r = _normalizar_regra(regra)
    t = r["tipo"]
    ind = f" de {r['indicador']}" if r["indicador"] else ""
    if t == "unidade":
        txt = f"{_fmt_rs(r['valor'])}" + (f" a cada {r['degrau']}" if r["degrau"] > 1 else " por unidade") + ind
        if r["teto"]:
            txt += f", teto {_fmt_rs(r['teto'])}"
    elif t == "meta":
        txt = f"bateu a meta, ganha {_fmt_rs(r['valor'])}"
        if r["extra_pct"]:
            txt += f" (+{_fmt_rs(r['extra_valor'])} a cada {_fmt_q(r['extra_pct'])}% acima)"
    elif t == "faixas":
        base = "% da meta" if r["faixas_base"] == "pct_meta" else "quantidade"
        txt = f"faixas por {base}: " + "; ".join(f"{_fmt_q(f['min'])}→{_fmt_rs(f['valor'])}" for f in r["faixas"])
        if r["faixas_modo"] == "por_unidade":
            txt += " (por unidade)"
    elif t == "percentual":
        txt = f"{_fmt_q(r['percentual'])}% sobre o faturamento"
    elif t == "ranking":
        txt = (("só o 1º lugar" if r["ranking_n"] == 1 else f"top {r['ranking_n']}")
               + {"GERENCIA": " por gerência", "EQUIPE": " por equipe"}.get(r["ranking_grupo"], "") + ind + ": "
               + "; ".join(_fmt_rs(x) for x in r["ranking_premios"]))
        if r["ranking_minimo"]:
            txt += f" (mínimo {_fmt_q(r['ranking_minimo'])} para concorrer)"
    elif t == "por_indicador":
        def _d_kp(kp):
            if kp.get("modo") == "unidade":
                return (f"{kp['nome']} {_fmt_rs(kp['valor'])}" + (f" a cada {kp['degrau']}" if kp["degrau"] > 1 else " por unidade")
                        + (f" (teto {_fmt_rs(kp['teto'])})" if kp["teto"] else ""))
            return f"{kp['nome']} {_fmt_rs(kp['valor'])} ao bater a meta" + (
                f" ({_fmt_q(kp['minimo_pct'])}%)" if kp["minimo_pct"] != 100 else "")
        txt = "por indicador: " + (" + ".join(_d_kp(kp) for kp in r["kpis"]) or "defina os indicadores")
    else:
        txt = "só a planilha (sem regra)"
    if r["gatilho_min"] and t != "ranking":
        txt += f" · libera com {_fmt_q(r['gatilho_min'])}" + (f" de {r['gatilho_col']}" if r["gatilho_col"] else "")
    return txt


def _limpar_regra_ia(dados, cols):
    """Converte o JSON da IA numa regra válida (coluna inexistente vira automático)."""
    if not isinstance(dados, dict):
        return None, {}
    regra = _normalizar_regra({k: v for k, v in dados.items() if k in _regra_padrao()})
    kpis_ok = []
    for kp in (dados.get("kpis") or [])[:3]:
        if isinstance(kp, dict):
            me, re_k = _achar_coluna(str(kp.get("meta") or ""), cols), _achar_coluna(str(kp.get("real") or ""), cols)
            if re_k and not re.search(r"PREMI|RANK|%", normalizar_texto(re_k) + re_k) and (
                    kp.get("modo") == "unidade" or (me and me != re_k)):
                kpis_ok.append(dict(kp, meta=me, real=re_k))
    regra["kpis"] = _normalizar_regra({"kpis": kpis_ok})["kpis"]
    if regra["tipo"] == "por_indicador" and len(regra["kpis"]) < 2:
        regra["tipo"] = "planilha"  # sem pelo menos 2 indicadores válidos não dá para usar
    for campo in ("indicador", "gatilho_col", "col_fat"):
        if regra[campo] and regra[campo] not in cols:
            achou = next((c for c in cols if normalizar_texto(c) == normalizar_texto(regra[campo])), "")
            regra[campo] = achou
    info = {k: str(dados.get(k) or "") for k in ("resumo", "condicoes", "gatilho_coletivo", "outros_cargos",
                                                 "duvidas", "confianca", "correcoes")}
    if info["confianca"] not in ("alta", "media", "baixa"):
        info["confianca"] = "baixa"
    # "Bateu a meta" já exige 100% da meta: mínimo de 100% numa coluna de % é repetido e só atrapalha
    if (regra["tipo"] == "meta" and regra["gatilho_min"] >= 99
            and _eh_col_percentual(regra["gatilho_col"] or regra["indicador"])):
        regra["gatilho_min"], regra["gatilho_col"] = 0.0, ""
        if _eh_col_percentual(regra["indicador"]):
            regra["indicador"] = ""
        info["correcoes"] = (info["correcoes"] + " · " if info["correcoes"] else "") + \
            "mínimo de 100% removido (o tipo \"bateu a meta\" já exige isso)"
    return regra, info


def _perfil_colunas(caminho, cols):
    """Resumo numérico das colunas (só vendedores, sem nomes) para a IA escolher os parâmetros."""
    try:
        df_res, _, _, err = ler_campanha_dinamica(caminho, os.path.getmtime(caminho))
        if err or df_res is None or df_res.empty:
            return "(sem dados)"
        if "CATEGORIA" in df_res.columns:
            cat = df_res["CATEGORIA"].fillna("").astype(str).map(normalizar_texto)
            df_res = df_res[~cat.str.contains(r"GERENTE|SUPERVISOR|COORDENADOR")]
        linhas = []
        for c in cols[:25]:
            if c not in df_res.columns:
                continue
            v = extrair_serie_numerica(df_res[c]).fillna(0.0)
            if v.empty:
                continue
            inteira = bool(((v - v.round()).abs() < 1e-9).all())
            linhas.append(f"- {c}: {len(v)} linhas, {(v == 0).mean() * 100:.0f}% zero, mín {v.min():g}, "
                          f"mediana {v.median():g}, máx {v.max():g}, soma {v.sum():g}"
                          + (", inteira" if inteira else ", com decimais"))
        return "\n".join(linhas) or "(sem colunas numéricas)"
    except Exception:
        return "(sem dados)"


def _resumo_config_para_ia(nome_campanha):
    dados = _carregar_config_campanhas()["campanhas"]
    partes = []
    atual = dados.get(nome_campanha)
    if isinstance(atual, dict):
        a = _normalizar_config(atual)
        partes.append(f"Atual: análise {_descrever_insight_cfg(a['insight'])}; premia por {a['premia_por']}; "
                      f"regra {_descrever_regra(a['regra'])}")
    outros = {n: c for n, c in dados.items() if n != nome_campanha}
    herd = _herdar_config(nome_campanha, outros)
    if herd:
        partes.append(f"Anterior ({herd.get('origem', '')}): análise {_descrever_insight_cfg(herd['insight'])}; "
                      f"premia por {herd['premia_por']}; regra {_descrever_regra(herd['regra'])}")
    return "\n".join(partes) or "(nenhuma)"


def _achar_coluna(nome, cols):
    if not nome:
        return ""
    if nome in cols:
        return nome
    return next((c for c in cols if normalizar_texto(c) == normalizar_texto(nome)), "")


def _limpar_params_ia(dados, cols):
    """Parâmetros do insight vindos da IA, só com colunas que existem e valores válidos."""
    p = dados if isinstance(dados, dict) else {}
    out = {}
    if str(p.get("analise") or "") in ANALISES_IA:
        out["analise"] = str(p["analise"])
    for campo in ("col_principal", "col_comparar", "par_meta", "par_real", "col_zerados"):
        c = _achar_coluna(str(p.get(campo) or ""), cols)
        if c:
            out[campo] = c
    if out.get("par_real") and re.search(r"PREMI|RANK|%", normalizar_texto(out["par_real"]) + out["par_real"]):
        out.pop("par_real")  # prêmio, ranking ou % nunca é realizado
    if out.get("par_meta") == out.get("par_real"):
        out.pop("par_meta", None), out.pop("par_real", None)
    crit = []
    for c in (p.get("criterios") or [])[:3]:
        if isinstance(c, dict):
            me, re_ = _achar_coluna(str(c.get("meta") or ""), cols), _achar_coluna(str(c.get("real") or ""), cols)
            if me and re_ and me != re_:
                crit.append({"nome": str(c.get("nome") or re_.title())[:40], "meta": me, "real": re_})
    if len(crit) >= 2:
        out["criterios"] = crit
    if p.get("premia_por") in PREMIA_POR:
        out["premia_por"] = p["premia_por"]
    ini, fim = _data_iso(p.get("vig_inicio")), _data_iso(p.get("vig_fim"))
    if ini and fim and ini <= fim and (fim - ini).days <= 370:
        out["vig_inicio"], out["vig_fim"] = ini.isoformat(), fim.isoformat()
    unid = re.sub(r"[^\w$ çãõáéíóúâêô-]", "", str(p.get("unidade") or ""), flags=re.I).strip()[:25]
    if unid:
        out["unidade"] = unid
    mot = p.get("motivos") if isinstance(p.get("motivos"), dict) else {}
    out["motivos"] = {str(k): str(v)[:160] for k, v in mot.items() if v}
    return out


def sugerir_regra_e_parametros(nome_campanha, caminho, cols, forcar=False):
    """Lê a mecânica com IA (uma chamada; a conferência só roda quando a confiança vem baixa).
    Devolve (regra|None, info, parametros, erro). Regra e parâmetros ficam em caches separados."""
    prov, api_key, modelo = obter_credencial_ia_ativa()
    if prov != "gemini" or not api_key:
        return None, {}, {}, "IA indisponível (chave do Gemini não encontrada)."
    mt = os.path.getmtime(caminho)
    _, _, imagens = extrair_imagens_mecanica(caminho, mt)
    texto = _texto_aba_mecanica(caminho)
    if not imagens and not texto:
        return None, {}, {}, "a planilha não tem arte nem texto de mecânica"
    hashes = [hashlib.sha256(b).hexdigest() for b in (imagens or [])]
    chave = _hash_texto(VERSAO_PROMPT_REGRA, nome_campanha, "|".join(cols), texto, *hashes)
    chave_p = _hash_texto(VERSAO_PROMPT_PARAMS, nome_campanha, "|".join(cols), texto, *hashes)
    cache = _carregar_cache_ia()
    hoje = datetime.now().strftime("%Y-%m-%d")
    item = (cache.get("regras_ia") or {}).get(chave)
    item_p = (cache.get("params_ia") or {}).get(chave_p)
    if item and item_p and not forcar:
        item["usado_em"] = item_p["usado_em"] = hoje
        _salvar_cache_ia(cache)
        return item["regra"], dict(item["info"], cache=True), dict(item_p["params"]), ""

    # Arte já lida antes (leitura da regra da versão anterior ou leitura dos insights de gestor):
    # reaproveita o texto dessa leitura e faz uma chamada SEM imagens. Sem leitura anterior: trabalho completo.
    leitura_previa, regra_previa = "", None
    if not forcar:
        if item:
            regra_previa = (item["regra"], item["info"])
        else:
            antigo = (cache.get("regras_ia") or {}).get(_hash_texto("regra-v1", nome_campanha, "|".join(cols), texto, *hashes))
            if antigo:
                regra_previa = (antigo["regra"], antigo["info"])
        if regra_previa:
            r_p, i_p = regra_previa
            leitura_previa += (f"Regra já lida da arte: {_descrever_regra(r_p)}. Resumo: {i_p.get('resumo', '')}. "
                               f"Condições: {i_p.get('condicoes', '')}. Gatilho coletivo: {i_p.get('gatilho_coletivo', '')}. "
                               f"Outros cargos: {i_p.get('outros_cargos', '')}. Dúvidas: {i_p.get('duvidas', '')}. ")
        mec = obter_regras_mecanica(imagens, permitir_chamada=False) if imagens else None
        if mec:
            leitura_previa += "Leitura da arte para os insights: " + json.dumps(
                {k_m: v_m for k_m, v_m in mec.items() if v_m not in (None, "", [], {})}, ensure_ascii=False)[:2500]
    sem_imagens = bool(leitura_previa)
    partes = [] if sem_imagens else (_preparar_imagens_para_ia(imagens, max_lado=1600, max_imagens=4) if imagens else [])
    lista_cols = ", ".join(cols) or "(nenhuma)"
    ref = date.fromtimestamp(mt)
    texto_ia = texto or "(vazio)"
    if sem_imagens:
        texto_ia = ("NÃO HÁ IMAGENS NESTA CHAMADA: a arte já foi lida antes e o resultado está abaixo; use-o como se "
                    "fosse a mecânica. " + leitura_previa + (f" Texto da aba de mecânica: {texto}" if texto else ""))
    try:
        p1 = PROMPT_REGRA_MECANICA.format(campanha=nome_campanha, colunas=lista_cols, texto=texto_ia,
                                          data_ref=ref.strftime("%d/%m/%Y"), perfil=_perfil_colunas(caminho, cols),
                                          anterior=_resumo_config_para_ia(nome_campanha))
        st.session_state["_gemini_ultimo_uso"] = None
        r1 = _chamar_gemini_com_fila(p1, api_key, modelo, partes_extras=partes or None, json_saida=True, max_tokens=4096)
        uso1 = st.session_state.get("_gemini_ultimo_uso") or {}
        final = _parse_json_ia(r1)
        if not isinstance(final, dict):
            return None, {}, {}, "a IA não devolveu uma leitura válida"
        uso2 = {}
        if str(final.get("confianca") or "").lower() == "baixa" and not sem_imagens:  # só confere quando a IA não tem certeza
            p2 = PROMPT_CONFERENCIA_REGRA.format(campanha=nome_campanha, colunas=lista_cols, texto=texto or "(vazio)",
                                                 leitura=json.dumps(final, ensure_ascii=False))
            st.session_state["_gemini_ultimo_uso"] = None
            r2 = _chamar_gemini_com_fila(p2, api_key, modelo, partes_extras=partes or None, json_saida=True,
                                         max_tokens=4096)
            uso2 = st.session_state.get("_gemini_ultimo_uso") or {}
            conferida = _parse_json_ia(r2)
            if isinstance(conferida, dict):
                final = conferida
    except Exception as e_ia:
        return None, {}, {}, f"erro na IA: {e_ia}"
    regra, info = _limpar_regra_ia(final, cols)
    if regra is None:
        return None, {}, {}, "a IA não devolveu uma regra válida"
    if regra_previa:  # a regra lida com a arte vale mais que a releitura em texto: só os parâmetros são novos
        regra, info = regra_previa[0], {k_i: v_i for k_i, v_i in regra_previa[1].items() if k_i not in ("cache", "tokens", "modelo")}
    params = _limpar_params_ia(final.get("parametros"), cols)
    info["tokens"] = int((uso1.get("total") or 0) + (uso2.get("total") or 0))
    info["modelo"] = uso2.get("modelo") or uso1.get("modelo") or ""
    if sem_imagens:
        info["fonte"] = "aproveitou a arte já lida (sem enviar imagens)"
    cache = _carregar_cache_ia()
    cache.setdefault("regras_ia", {})[chave] = {"regra": regra, "info": info, "criado_em": hoje, "usado_em": hoje}
    cache.setdefault("params_ia", {})[chave_p] = {"params": params, "criado_em": hoje, "usado_em": hoje}
    _salvar_cache_ia(cache)
    return regra, info, params, ""


def sugerir_regra_por_ia(nome_campanha, caminho, cols, forcar=False):
    regra, info, _, erro = sugerir_regra_e_parametros(nome_campanha, caminho, cols, forcar)
    return regra, info, erro


def _colunas_numericas_campanha(caminho):
    try:
        df_res, anc, _, err = ler_campanha_dinamica(caminho, os.path.getmtime(caminho))
        if err or df_res.empty:
            return []
        return [c for c in df_res.columns if c not in anc and extrair_serie_numerica(df_res[c]).notna().any()]
    except Exception:
        return []



CAMPOS_PARAMS = {"analise": "Análise", "par": "Meta x realizado", "col_zerados": "Coluna de zerados",
                 "premia_por": "Como a campanha premia", "vigencia": "Vigência", "unidade": "Unidade do indicador"}


def _fmt_data_br(iso):
    d = _data_iso(iso)
    return d.strftime("%d/%m/%Y") if d else "—"


def _linhas_params(params, cfg, inds_atuais, ref):
    """[(campo, atual, sugerido, motivo)] só com o que a IA sugeriu diferente do que vale hoje."""
    cfg = _normalizar_config(cfg)
    mot = params.get("motivos") or {}
    ins = cfg["insight"]
    linhas = []
    if params.get("analise"):
        sug_ins = {"modo": MODOS_INSIGHT[ANALISES_IA[params["analise"]]],
                   "col_a": params.get("col_principal", ""), "col_b": params.get("col_comparar", "")}
        if _descrever_insight_cfg(sug_ins) != _descrever_insight_cfg(ins):
            linhas.append(("analise", _descrever_insight_cfg(ins), _descrever_insight_cfg(sug_ins),
                           mot.get("analise") or mot.get("col_principal") or ""))
    pares_sug = params.get("criterios") or ([{"meta": params["par_meta"], "real": params["par_real"]}]
                                            if params.get("par_meta") and params.get("par_real") else [])
    if pares_sug:
        atuais = [(i["meta"], i["real"]) for i in inds_atuais]
        sug = [(p["meta"], p["real"]) for p in pares_sug]
        if sorted(sug) != sorted(atuais):
            txt = lambda ps: " + ".join(f"{r} / {m}" for m, r in ps) or "não detectado"
            linhas.append(("par", txt(atuais), txt(sug) + (" (precisa bater todos)" if len(sug) > 1 else ""),
                           mot.get("criterios") or mot.get("par_real") or mot.get("par_meta") or ""))
    if params.get("col_zerados") and cfg["ocultar_zerados"] and params["col_zerados"] != cfg["col_zerados"]:
        linhas.append(("col_zerados", cfg["col_zerados"], params["col_zerados"], mot.get("col_zerados", "")))
    if params.get("premia_por") and params["premia_por"] != cfg["premia_por"]:
        linhas.append(("premia_por", PREMIA_POR[cfg["premia_por"]], PREMIA_POR[params["premia_por"]],
                       mot.get("premia_por", "")))
    if params.get("vig_inicio"):
        ini, fim, _ = vigencia_campanha(cfg.get("_nome", ""), ref, cfg)
        if (ini.isoformat(), fim.isoformat()) != (params["vig_inicio"], params["vig_fim"]):
            linhas.append(("vigencia", f"{ini.strftime('%d/%m/%Y')} a {fim.strftime('%d/%m/%Y')}",
                           f"{_fmt_data_br(params['vig_inicio'])} a {_fmt_data_br(params['vig_fim'])}",
                           mot.get("vig_inicio") or mot.get("vigencia") or ""))
    if params.get("unidade") and normalizar_texto(params["unidade"]) != normalizar_texto(cfg.get("unidade", "")):
        linhas.append(("unidade", cfg.get("unidade") or "automática", params["unidade"], mot.get("unidade", "")))
    return linhas


def _aplicar_params_em_cfg(cfg, params, campos):
    novo = _normalizar_config(cfg)
    if "analise" in campos and params.get("analise"):
        novo["insight"] = dict(novo["insight"], modo=MODOS_INSIGHT[ANALISES_IA[params["analise"]]],
                               col_a=params.get("col_principal", ""), col_b=params.get("col_comparar", ""))
    if "par" in campos:
        pares = params.get("criterios") or ([{"nome": (params.get("unidade") or params["par_real"]).title(),
                                              "meta": params["par_meta"], "real": params["par_real"]}]
                                            if params.get("par_meta") and params.get("par_real") else [])
        if pares:
            ind = dict(novo["insight"].get("indicadores") or {})
            ind["manual"] = [{"nome": p.get("nome", "") or p["real"].title(), "meta": p["meta"], "real": p["real"]}
                             for p in pares[:3]]
            if len(pares) > 1:
                ind["regra"] = "todos"
            novo["insight"] = dict(novo["insight"], indicadores=ind)
    if "col_zerados" in campos and params.get("col_zerados"):
        novo["col_zerados"] = params["col_zerados"]
    if "premia_por" in campos and params.get("premia_por"):
        novo["premia_por"] = params["premia_por"]
    if "vigencia" in campos and params.get("vig_inicio"):
        novo["vigencia"] = {"inicio": params["vig_inicio"], "fim": params["vig_fim"], "origem": "ia"}
    if "unidade" in campos and params.get("unidade"):
        novo["unidade"] = params["unidade"]
    return novo


def _aplicar_params_nos_widgets(k, params, cols_camp, campos):
    """Leva a sugestão para os campos da tela (vale só ao clicar em Salvar)."""
    if "analise" in campos and params.get("analise"):
        st.session_state[f"{k}_modo"] = MODOS_INSIGHT[ANALISES_IA[params["analise"]]]
        if params.get("col_principal") in cols_camp:
            st.session_state[f"{k}_a"] = params["col_principal"]
        if params.get("col_comparar") in cols_camp:
            st.session_state[f"{k}_b"] = params["col_comparar"]
    if "par" in campos:
        pares = params.get("criterios") or ([{"nome": "", "meta": params["par_meta"], "real": params["par_real"]}]
                                            if params.get("par_meta") and params.get("par_real") else [])
        if pares:
            for i_m in range(3):
                p = pares[i_m] if i_m < len(pares) else {}
                st.session_state[f"{k}_man{i_m}_nome"] = p.get("nome", "") or (str(p.get("real", "")).title() if p else "")
                st.session_state[f"{k}_man{i_m}_meta"] = p.get("meta", "") if p.get("meta") in cols_camp else ""
                st.session_state[f"{k}_man{i_m}_real"] = p.get("real", "") if p.get("real") in cols_camp else ""
            if len(pares) > 1:
                st.session_state[f"{k}_regra"] = "todos"
    if "col_zerados" in campos and params.get("col_zerados") in cols_camp:
        st.session_state[f"{k}_cz"] = params["col_zerados"]
    if "premia_por" in campos and params.get("premia_por") in PREMIA_POR:
        st.session_state[f"{k}_premia"] = params["premia_por"]
    if "vigencia" in campos and params.get("vig_inicio"):
        st.session_state[f"{k}_vig_auto"] = False
        st.session_state[f"{k}_vig_ini"] = _data_iso(params["vig_inicio"])
        st.session_state[f"{k}_vig_fim"] = _data_iso(params["vig_fim"])
        st.session_state[f"{k}_vig_origem"] = "ia"
    if "unidade" in campos and params.get("unidade"):
        st.session_state[f"{k}_unid"] = params["unidade"]


def _salvar_params_campanha(camp, params, campos):
    dados = _carregar_config_campanhas()
    base = dict(dados["campanhas"].get(camp) or {})
    if not base:
        df_b = globals().get("df_banco")
        base = _normalizar_config(_herdar_config(camp, dict(dados["campanhas"]))
                                  or (_config_campanha_sugerida(camp, _listar_gerencias_banco(df_b)) if df_b is not None else {}))
    salvar_config_campanha(camp, _aplicar_params_em_cfg(base, params, campos))


def _mostrar_params_ia(camp, params, arquivos, chave, ao_aplicar):
    """Quadro Atual -> Sugerido dos parâmetros do insight. ao_aplicar(campos) aplica os campos escolhidos."""
    cfg_c = dict(_carregar_config_campanhas()["campanhas"].get(camp) or {}, _nome=camp)
    cam = arquivos.get(camp)
    ref = date.fromtimestamp(os.path.getmtime(cam)) if cam and os.path.exists(cam) else date.today()
    try:
        inds = _indicadores_da_campanha(camp, arquivos, globals().get("df_banco"))
        manual = ((cfg_c.get("insight") or {}).get("indicadores") or {}).get("manual") or []
        if manual:
            inds = [{"meta": m["meta"], "real": m["real"]} for m in manual]
    except Exception:
        inds = []
    linhas = _linhas_params(params, cfg_c, inds, ref)
    if not linhas:
        st.caption("Parâmetros do insight: a leitura da IA confere com a configuração atual.")
        return
    st.markdown("**Parâmetros do insight sugeridos** (atual → sugerido)")
    for campo, atual, sug, motivo in linhas:
        c1, c2, c3 = st.columns([1.3, 3.6, 1.1], vertical_alignment="center")
        c1.markdown(f"**{CAMPOS_PARAMS[campo]}**")
        c2.markdown(f"{html.escape(str(atual))} → **{html.escape(str(sug))}**"
                    + (f"<br><span style='color:#64748b;font-size:12px'>{html.escape(motivo)}</span>" if motivo else ""),
                    unsafe_allow_html=True)
        if c3.button("Aplicar", key=f"{chave}_{campo}", use_container_width=True):
            ao_aplicar([campo])
    if len(linhas) > 1 and st.button(f"Aplicar todos os parâmetros ({len(linhas)})", key=f"{chave}_todos"):
        ao_aplicar([l[0] for l in linhas])


def _salvar_regra_campanha(camp, regra, status):
    """Grava só a regra na config da campanha (mantém o resto)."""
    dados = _carregar_config_campanhas()
    base = dict(dados["campanhas"].get(camp) or {})
    if not base:  # nunca cria config "vazia": herda da campanha anterior ou usa a sugerida, como no resto do portal
        df_b = globals().get("df_banco")
        base = _normalizar_config(_herdar_config(camp, dict(dados["campanhas"]))
                                  or (_config_campanha_sugerida(camp, _listar_gerencias_banco(df_b)) if df_b is not None else {}))
    base["regra"] = dict(_normalizar_regra(regra), status=status)
    salvar_config_campanha(camp, base)


def renderizar_sugestao_regra_ia(k, camp, arquivos, cols_camp):
    """Bloco dentro da seção 5: sugerir regra pela mecânica para esta campanha ou para várias."""
    prov, api_key, _ = obter_credencial_ia_ativa()
    st.markdown("**✨ Preencher pela mecânica com IA**")
    if prov != "gemini" or not api_key:
        st.caption("IA indisponível: chave GEMINI_API_KEY não encontrada.")
        return
    marcadas_tab = st.session_state.pop("rgia_tab_pend", None)
    if marcadas_tab:  # linhas marcadas na tabela do topo
        st.session_state["rgia_escopo"] = "selecionadas"
        st.session_state["rgia_campanhas"] = [c for c in marcadas_tab if c in arquivos]
    escopo = st.radio("Aplicar em:", options=["esta", "selecionadas"], horizontal=True, key="rgia_escopo",
                      format_func=lambda x: "Apenas esta campanha" if x == "esta" else "Todas as campanhas selecionadas")
    alvos = [camp]
    if escopo == "selecionadas":
        todas = list(arquivos.keys())
        if st.session_state.get("rgia_todas_pend"):
            st.session_state["rgia_campanhas"] = todas
            st.session_state.pop("rgia_todas_pend")
        c_a, c_b = st.columns([4, 1.2], vertical_alignment="bottom")
        with c_a:
            alvos = st.multiselect("Campanhas:", options=todas, key="rgia_campanhas")
        with c_b:
            if st.button("Selecionar todas", key="rgia_sel_todas", use_container_width=True):
                st.session_state["rgia_todas_pend"] = True
                st.rerun()
    st.caption("Lê a arte (e o texto) da mecânica de cada campanha numa chamada só (consumo moderado; a conferência "
               "extra só roda quando a própria IA não tem certeza) e sugere a regra de premiação e os parâmetros do "
               "insight (tipo de análise, meta x realizado, zerados, como premia, vigência e unidade). Regra e "
               "parâmetros ficam em caches separados: ler de novo a mesma arte não gasta tokens. Gerências e equipes "
               "nunca são alteradas. Nada vale antes da sua confirmação.")
    forcar_ia = st.checkbox("Ler a arte de novo (ignorar o que já foi lido)", key="rgia_forcar",
                            help="Use quando a leitura anterior saiu errada. Gasta tokens de uma leitura completa por campanha.")
    if st.button("✨ Sugerir regra e parâmetros pela mecânica", key="rgia_rodar", disabled=not alvos, type="primary"):
        resultados = {}
        barra = st.progress(0.0, text="Começando...")
        for i, c in enumerate(alvos, start=1):
            barra.progress((i - 1) / len(alvos), text=f"Lendo a mecânica de {c} ({i} de {len(alvos)})...")
            cam = arquivos.get(c)
            cols_c = cols_camp if c == camp else _colunas_numericas_campanha(cam)
            r_c, inf_c, par_c, err_c = sugerir_regra_e_parametros(c, cam, cols_c, forcar=bool(forcar_ia))
            resultados[c] = (r_c, inf_c, err_c)
            if par_c:
                st.session_state.setdefault("rgia_params", {})[c] = par_c
        barra.progress(1.0, text="Concluído.")
        if escopo == "esta" and resultados.get(camp, (None,))[0]:
            regra_s, info_s, _ = resultados[camp]
            st.session_state[f"{k}_rg_pendente"] = dict(regra_s, status="sugerida_ia", origem="IA (mecânica)",
                                                        prova=f"confiança {info_s.get('confianca')}")
            st.session_state["rgia_info_esta"] = (camp, info_s)
            st.rerun()
        st.session_state["rgia_resultados"] = resultados
        st.rerun()

    info_esta = st.session_state.get("rgia_info_esta")
    if not (info_esta and info_esta[0] == camp) and (st.session_state.get("rgia_params_esta") or ("",))[0] == camp:
        info_esta = (camp, {})  # veio do "Abrir para revisar": mostra o quadro de parâmetros desta campanha
    if info_esta and info_esta[0] == camp:
        _mostrar_info_ia(info_esta[1])
        par_esta = (st.session_state.get("rgia_params") or {}).get(camp)
        if par_esta:
            def _aplicar_esta(campos, _k=k, _p=par_esta):
                st.session_state[f"{_k}_par_pendente"] = (_p, campos)
                st.rerun()
            _mostrar_params_ia(camp, par_esta, arquivos, f"rgia_par_esta_{_hash_texto(camp)[:8]}", _aplicar_esta)

    resultados = st.session_state.get("rgia_resultados") or {}
    if resultados:
        st.markdown("**Sugestões da IA** · confira cada uma; ao confirmar, a regra passa a valer na campanha")
        altas = [c for c, (r, inf, err) in resultados.items() if r and inf.get("confianca") == "alta" and r["tipo"] != "planilha"]
        for c, (r, inf, err) in resultados.items():
            with st.container(border=True):
                if not r:
                    st.markdown(f"**{html.escape(c)}** — ⚠️ {html.escape(err or 'sem sugestão')}")
                    continue
                icone = {"alta": "🟢", "media": "🟡", "baixa": "🔴"}.get(inf.get("confianca"), "⚪")
                st.markdown(f"**{html.escape(c)}** — {icone} confiança {inf.get('confianca')} · "
                            f"{html.escape(_descrever_regra(r))}")
                _mostrar_info_ia(inf)
                cam_c = arquivos.get(c)
                h_c = _hash_texto(c)[:10]
                if (str(inf.get("gatilho_coletivo") or "").strip() and cam_c and os.path.exists(cam_c)
                        and not ler_meta_distribuidora(cam_c, os.path.getmtime(cam_c))):
                    st.warning("🎯 A mecânica cita meta da Distribuidora/coletiva, mas a planilha não tem a aba \"Meta Distribuidora\".")
                par_c = (st.session_state.get("rgia_params") or {}).get(c)
                if par_c:
                    def _aplicar_sel(campos, _c=c, _p=par_c):
                        _salvar_params_campanha(_c, _p, campos)
                        st.session_state["cfg_msg"] = f"Parâmetros de '{_c}' aplicados: " + ", ".join(
                            CAMPOS_PARAMS[x] for x in campos) + "."
                        if _c == camp:
                            st.session_state[f"{k}_par_pendente"] = (_p, campos)
                        st.rerun()
                    _mostrar_params_ia(c, par_c, arquivos, f"rgia_par_{h_c}", _aplicar_sel)
                b1, b2 = st.columns(2)
                h = _hash_texto(c)[:10]
                if b1.button("✅ Confirmar esta regra", key=f"rgia_ok_{h}", use_container_width=True,
                             disabled=r["tipo"] == "planilha"):
                    _salvar_regra_campanha(c, dict(r, origem="IA (mecânica)", prova=f"confiança {inf.get('confianca')}"),
                                           "confirmada")
                    if c == camp:
                        st.session_state[f"{k}_rg_pendente"] = dict(r, status="confirmada", origem="IA (mecânica)",
                                                                    prova=f"confiança {inf.get('confianca')}")
                    resultados.pop(c, None)
                    st.session_state["cfg_msg"] = f"Regra de '{c}' confirmada."
                    st.rerun()
                if b2.button("✏️ Abrir para revisar", key=f"rgia_rev_{h}", use_container_width=True):
                    st.session_state["cfg_camp_ir"] = c
                    par_rev = (st.session_state.get("rgia_params") or {}).get(c)
                    if par_rev:
                        st.session_state["rgia_params_esta"] = (c, par_rev)
                    st.session_state["rgia_pendente_campanha"] = (c, dict(r, status="sugerida_ia", origem="IA (mecânica)",
                                                                        prova=f"confiança {inf.get('confianca')}"), inf)
                    resultados.pop(c, None)
                    st.rerun()
        c_x1, c_x2 = st.columns(2)
        if altas and c_x1.button(f"✅ Confirmar todas de confiança alta ({len(altas)})", key="rgia_ok_altas"):
            for c in altas:
                r, inf, _ = resultados[c]
                _salvar_regra_campanha(c, dict(r, origem="IA (mecânica)", prova="confiança alta"), "confirmada")
                if c == camp:
                    st.session_state[f"{k}_rg_pendente"] = dict(r, status="confirmada", origem="IA (mecânica)",
                                                                prova="confiança alta")
                resultados.pop(c, None)
            st.session_state["cfg_msg"] = f"{len(altas)} regra(s) confirmada(s)."
            st.rerun()
        if c_x2.button("Limpar sugestões", key="rgia_limpar"):
            st.session_state.pop("rgia_resultados", None)
            st.rerun()


def _mostrar_info_ia(inf):
    partes = []
    for rot, ch in (("Resumo", "resumo"), ("Condições (a planilha conta)", "condicoes"),
                    ("Gatilho coletivo", "gatilho_coletivo"), ("Outros cargos", "outros_cargos"),
                    ("Dúvidas", "duvidas"), ("Correções na conferência", "correcoes")):
        if inf.get(ch):
            partes.append(f"{rot}: {inf[ch]}")
    extra = []
    if inf.get("cache"):
        extra.append("reaproveitado do cache, sem gasto de tokens")
    elif inf.get("fonte"):
        extra.append(inf["fonte"] + (f" · {inf['tokens']:,} tokens".replace(",", ".") if inf.get("tokens") else ""))
    elif inf.get("tokens"):
        extra.append(f"{inf.get('modelo', '')} · {inf['tokens']:,} tokens".replace(",", "."))
    if partes or extra:
        st.caption(" · ".join(partes + extra))


def renderizar_tela_configuracao(arquivos, df_banco):
    if "cfg_camp_ir" in st.session_state:  # "Abrir para revisar" pediu outra campanha
        st.session_state["cfg_camp_sel"] = st.session_state.pop("cfg_camp_ir")
    st.title("⚙️ Configuração das campanhas")
    st.caption(
        "Esta é a configuração padrão do **Disparo de E-mails** e da **Exportação PDF/PPT**. "
        "Nos envios, a opção \"Ajustes só para este envio\" muda apenas aquele disparo. "
        "Campanhas novas herdam a configuração da campanha anterior de nome parecido e ficam marcadas para revisão."
    )
    tab_camp, tab_cal = st.tabs(["⚙️ Por campanha", "📅 Calendário geral"])
    with tab_cal:
        _renderizar_calendario_geral()
    with tab_camp:
        _renderizar_config_campanhas(arquivos, df_banco)


def _renderizar_config_campanhas(arquivos, df_banco):
    msg = st.session_state.pop("cfg_msg", None)
    if msg:
        st.success(msg)

    renderizar_preparo_leitura(arquivos)

    gerencias = _listar_gerencias_banco(df_banco)
    lista = list(arquivos.keys())
    configs = obter_configs_campanhas(lista, gerencias)

    df_resumo = pd.DataFrame([
        {
            "Status": "⚠️ Revisar" if cfg["revisar"] else "✅ Conferida",
            "Campanha": nome,
            "Gerências": ", ".join(cfg["gerencias"]) or "—",
            "Restrição de equipe": "; ".join(f"{g}: {', '.join(e)}" for g, e in cfg["equipes_por_gerencia"].items()) or "—",
            "Insight": _descrever_insight_cfg(cfg["insight"]),
            "Zerados": (cfg["col_zerados"] if cfg["ocultar_zerados"] else "não oculta"),
            "Origem": cfg["origem"] or "—",
        }
        for nome, cfg in configs.items()
    ])
    try:
        evento_tab = st.dataframe(df_resumo, hide_index=True, use_container_width=True, key="cfg_tab_resumo",
                                  on_select="rerun", selection_mode="multi-row")
        linhas_sel = list(getattr(getattr(evento_tab, "selection", None), "rows", []) or [])
    except TypeError:  # Streamlit antigo: tabela sem seleção por clique
        st.dataframe(df_resumo, hide_index=True, use_container_width=True)
        linhas_sel = []
    if not lista:
        return

    # Linhas marcadas na tabela. Só reage quando a marcação muda, para não travar a troca feita
    # direto na caixa "Campanha para editar".
    marcadas = [df_resumo.iloc[i]["Campanha"] for i in linhas_sel if i < len(df_resumo)]
    anteriores = list(st.session_state.get("cfg_tab_ultima_sel") or [])
    if marcadas != anteriores:
        st.session_state["cfg_tab_ultima_sel"] = marcadas
        novas = [c for c in marcadas if c not in anteriores]
        alvo = novas[-1] if novas else (marcadas[0] if len(marcadas) == 1 else None)
        if alvo in lista:
            st.session_state["cfg_camp_sel"] = alvo
        if len(marcadas) > 1:  # várias marcadas -> já vão para a leitura da mecânica com IA (seção 5)
            st.session_state["rgia_tab_pend"] = marcadas
    if len(marcadas) > 1:
        st.info(f"{len(marcadas)} campanhas marcadas. Na seção 5 (Regra de premiação), "
                f"\"Preencher pela mecânica com IA\" já vem com elas em \"Todas as campanhas selecionadas\".")
    else:
        st.caption("Clique numa linha para editar a campanha abaixo. Marque várias linhas para sugerir as regras "
                   "de premiação delas de uma vez com IA (seção 5).")

    ultima = st.session_state.get("cfg_camp_ultima")
    if "cfg_camp_sel" not in st.session_state and ultima in lista:
        st.session_state["cfg_camp_sel"] = ultima
    camp = st.selectbox(
        "Campanha para editar:",
        options=lista,
        format_func=lambda c: ("⚠️ " if configs[c]["revisar"] else "✅ ") + c,
        key="cfg_camp_sel",
    )
    cfg = configs[camp]
    k = f"cfg_{_hash_texto(camp)[:10]}"

    _, mapa_metricas, _ = mapear_metricas_por_campanha([camp], arquivos, df_banco)
    cols_camp = mapa_metricas.get(camp, [])

    # Sempre recarrega a configuração salva quando a campanha entra na tela
    # (o Streamlit descarta os valores dos campos que saem da tela ao trocar de campanha ou voltar ao painel)
    carregar = st.session_state.pop("cfg_carregar_de", None)
    if carregar and carregar[0] == camp:
        _aplicar_config_nos_widgets(k, carregar[1], gerencias, cols_camp, df_banco)
        st.session_state[f"{k}_snap_pend"] = False  # copiado/sugerido ainda não está salvo: mantém a base anterior
    elif (
        st.session_state.get("cfg_camp_carregada") != camp
        or not st.session_state.get(f"{k}_init")
        or f"{k}_gers" not in st.session_state
        or f"{k}_modo" not in st.session_state
    ):
        _aplicar_config_nos_widgets(k, cfg, gerencias, cols_camp, df_banco)
    st.session_state["cfg_camp_carregada"] = camp
    st.session_state["cfg_camp_ultima"] = camp
    par_pend = st.session_state.pop(f"{k}_par_pendente", None)
    if par_pend:  # parâmetros sugeridos pela IA -> campos da tela (só valem ao Salvar)
        _aplicar_params_nos_widgets(k, par_pend[0], cols_camp, par_pend[1])
        st.session_state["cfg_msg_par"] = "Parâmetros sugeridos pela IA aplicados na tela. Confira e clique em **Salvar**."
    if st.session_state.get("cfg_msg_par"):
        st.info(st.session_state.pop("cfg_msg_par"))

    if cfg["revisar"]:
        st.info(f"Configuração {cfg['origem'] or 'automática'}. Confira e clique em **Salvar** para confirmar.")
    area_nao_salvo = st.empty()

    with st.container(border=True):  # assistente: preenche as abas abaixo (regra, análise, vigência, unidade)
        renderizar_sugestao_regra_ia(k, camp, arquivos, cols_camp)

    tab_part, tab_ins, tab_tab, tab_cal_pr, tab_regra = st.tabs(
        ["👥 Participantes", "💡 Insight", "📋 Tabela e anexo", "📅 Calendário e premiação", "🏆 Regra"])
    with tab_part:
        st.markdown("**Quem recebe**")
        gers_sel = st.multiselect(
            "Gerências que recebem esta campanha:",
            options=gerencias,
            placeholder="Escolha as gerências...",
            key=f"{k}_gers",
        )
        if gers_sel:
            st.caption("Equipes por gerência (vazio = todas as equipes da gerência):")
        for g in gers_sel:
            opts = _equipes_da_gerencia_banco(df_banco, g)
            c_l, c_s = st.columns([1.6, 3.0], vertical_alignment="center")
            with c_l:
                st.markdown(f"**{g}**")
            with c_s:
                st.multiselect(
                    f"Equipes de {g}:",
                    options=opts,
                    placeholder="Todas as equipes",
                    key=f"{k}_eq_{normalizar_texto(g)}",
                    label_visibility="collapsed",
                )

    with tab_ins:
        st.markdown("**Insight de gerentes e supervisores**")
        st.caption("Resultado, ritmo, atingimento individual e foco já entram sempre que a campanha tem META e REALIZADO. Aqui você escolhe a visão adicional.")
        inds_camp = _indicadores_da_campanha(camp, arquivos, df_banco)
        cfg_ind_widget = {}
        if len(inds_camp) >= 2:
            nomes_inds = [i["nome"] for i in inds_camp]
            st.markdown("**Indicadores da campanha**")
            if not st.session_state.get(f"{k}_inds") or any(x not in nomes_inds for x in st.session_state.get(f"{k}_inds", [])):
                st.session_state[f"{k}_inds"] = list(nomes_inds)
            c_i1, c_i2, c_i3 = st.columns([2.0, 1.4, 1.9], vertical_alignment="bottom")
            with c_i1:
                inds_sel = st.multiselect("Indicadores no insight:", options=nomes_inds, key=f"{k}_inds")
            opcoes_princ = inds_sel or nomes_inds
            if st.session_state.get(f"{k}_princ") not in opcoes_princ:
                st.session_state[f"{k}_princ"] = opcoes_princ[0]
            with c_i2:
                princ = st.selectbox("Indicador principal:", options=opcoes_princ, key=f"{k}_princ",
                                     help="Puxa ritmo, projeção, destaques e foco.")
            if st.session_state.get(f"{k}_regra") not in REGRAS_GANHO:
                st.session_state[f"{k}_regra"] = "todos"
            with c_i3:
                regra_sel = st.selectbox("Regra para ganhar:", options=list(REGRAS_GANHO.keys()),
                                         format_func=lambda r: REGRAS_GANHO[r], key=f"{k}_regra")
            cfg_ind_widget = {"selecionados": list(inds_sel), "principal": princ, "regra": regra_sel}
            st.caption("Detectados pelo nome das colunas: " + " · ".join(
                f"{i['nome']} ({i['meta']} / {i['real']})" for i in inds_camp))
        elif len(inds_camp) == 1:
            st.caption(f"Meta e realizado detectados: **{inds_camp[0]['meta']}** / **{inds_camp[0]['real']}**.")
        elif cols_camp:
            st.warning("Não encontrei o par meta/realizado nesta campanha. Defina abaixo para ter resultado, ritmo e atingimento no insight.")
        _conferencia_meta_distribuidora(arquivos.get(camp), camp, cols_camp)

        if cols_camp:
            tem_manual = any(st.session_state.get(f"{k}_man{i_m}_meta") for i_m in range(3))
            with st.expander("Definir indicadores manualmente (quando a detecção não acertar)",
                             expanded=tem_manual or not inds_camp):
                st.caption("Preenchido aqui, substitui a detecção automática. Deixe em branco para usar a detecção.")
                opcoes_m = [""] + list(cols_camp)
                manual_widget = []
                for i_m in range(3):
                    for suf in ("meta", "real"):
                        if st.session_state.get(f"{k}_man{i_m}_{suf}") not in opcoes_m:
                            st.session_state[f"{k}_man{i_m}_{suf}"] = ""
                    c_n, c_me, c_re = st.columns([1.4, 1.6, 1.6], vertical_alignment="bottom")
                    with c_n:
                        nome_m = st.text_input(f"Indicador {i_m + 1}", key=f"{k}_man{i_m}_nome", placeholder="Ex.: Positivação")
                    with c_me:
                        meta_m = st.selectbox("Coluna de meta", opcoes_m, key=f"{k}_man{i_m}_meta",
                                              format_func=lambda x: x or "—")
                    with c_re:
                        real_m = st.selectbox("Coluna de realizado", opcoes_m, key=f"{k}_man{i_m}_real",
                                              format_func=lambda x: x or "—")
                    if meta_m and real_m and meta_m != real_m:
                        manual_widget.append({"nome": (nome_m or "").strip(), "meta": meta_m, "real": real_m})
                if manual_widget:
                    cfg_ind_widget = {**cfg_ind_widget, "manual": manual_widget}
        c_m, c_a, c_b = st.columns([2.0, 1.6, 1.6], vertical_alignment="bottom")
        with c_m:
            modo = st.selectbox("Análise:", options=MODOS_INSIGHT, key=f"{k}_modo")
        col_a, col_b = "", ""
        if modo not in (MODOS_INSIGHT[0], MODOS_INSIGHT[7], MODOS_INSIGHT[8]):
            if not cols_camp:
                st.warning("Não encontrei colunas numéricas nesta campanha.")
            else:
                if st.session_state.get(f"{k}_a") not in cols_camp:
                    st.session_state[f"{k}_a"] = cols_camp[-1]
                with c_a:
                    col_a = st.selectbox("Coluna principal:", options=cols_camp, key=f"{k}_a")
                if modo == MODOS_INSIGHT[1]:
                    ops_b = [c for c in cols_camp if c != col_a]
                    if ops_b:
                        if st.session_state.get(f"{k}_b") not in ops_b:
                            st.session_state[f"{k}_b"] = ops_b[0]
                        with c_b:
                            col_b = st.selectbox("Comparar com:", options=ops_b, key=f"{k}_b")
                if modo == MODOS_INSIGHT[3] and tipo_coluna(col_a, pd.Series(dtype=float)) != "pct":
                    st.caption("O Funil trabalha com colunas de %. Se a coluna escolhida não for %, ele usa a primeira coluna de % da campanha.")
        if modo in MODOS_INSIGHT[5:]:
            st.caption(DESCRICAO_MODOS_NOVOS.get(modo, ""))
        unidade_ind = st.text_input("Unidade do indicador (opcional):", key=f"{k}_unid",
                                    placeholder="Ex.: positivações, PDVs, cupons, caixas",
                                    help="Como os números do indicador principal aparecem no insight "
                                         "(\"faltam 12 positivações\"). Em branco: o portal deduz pelo nome da coluna.")
        _checar_parametros_insight(cfg, cols_camp)

    with tab_tab:
        st.markdown("**Tabela e anexo**")
        c_z1, c_z2, c_z3 = st.columns([1.6, 2.2, 1.6], vertical_alignment="center")
        with c_z1:
            oz = st.checkbox("Ocultar vendedores zerados", key=f"{k}_oz",
                             help="Vale para as visões de Gerente e Supervisor (e-mail e PDF/PPT).")
        cz = OPCAO_ULTIMA_COL_ZERADOS
        with c_z2:
            if oz:
                opcoes_z = [OPCAO_ULTIMA_COL_ZERADOS] + cols_camp
                if st.session_state.get(f"{k}_cz") not in opcoes_z:
                    st.session_state[f"{k}_cz"] = OPCAO_ULTIMA_COL_ZERADOS
                cz = st.selectbox("Coluna para identificar zerados:", options=opcoes_z, key=f"{k}_cz",
                                  label_visibility="collapsed")
        with c_z3:
            mec = st.checkbox("Incluir mecânica no anexo", key=f"{k}_mec")

    with tab_cal_pr:
        st.markdown("**Momento do e-mail, premiação e vigência**")
        c_mo1, c_mo2 = st.columns([2.0, 2.4], vertical_alignment="center")
        with c_mo1:
            if st.session_state.get(f"{k}_modelo") not in MODELOS_INSIGHT_EMAIL:
                st.session_state[f"{k}_modelo"] = "parcial"
            modelo_padrao = st.selectbox(
                "Momento padrão (página e e-mail):", options=list(MODELOS_INSIGHT_EMAIL.keys()),
                format_func=lambda m: MODELOS_INSIGHT_EMAIL[m], key=f"{k}_modelo",
                help="Pode ser trocado na página da campanha e no disparo, só para aquele momento.",
            )
        with c_mo2:
            premiar_gestores = st.checkbox(
                "Premiar gestores (mostrar no Fechamento)", key=f"{k}_premg",
                help="Valores de prêmio que já vierem na planilha para Gerente/Supervisor aparecem sempre. "
                     "Marcado: se a planilha não tiver valor, o Fechamento avisa que a apuração é manual. "
                     "O prêmio do gestor nunca é a soma dos vendedores.",
            )
            if f"{k}_somag" not in st.session_state:
                st.session_state[f"{k}_somag"] = False
            somar_gestores = st.checkbox(
                "Somar vendedores nas linhas de Gerente/Supervisor zeradas", key=f"{k}_somag",
                help="Desmarcado (padrão): a linha do gestor fica como veio na planilha. "
                     "Marcado: linha de gestor que vem zerada recebe a soma dos vendedores da equipe/gerência. "
                     "Linhas que já trazem valores nunca são alteradas. Prêmio não é somado.",
            )
        if st.session_state.get(f"{k}_premia") not in PREMIA_POR:
            st.session_state[f"{k}_premia"] = "vendedor"
        premia_por = st.radio(
            "Como a campanha premia:", options=list(PREMIA_POR.keys()), format_func=lambda p: PREMIA_POR[p],
            key=f"{k}_premia", horizontal=True,
            help="Define a situação da campanha no painel \"Todas as campanhas\". Por vendedor: conta quantos "
                 "vendedores estão no ritmo de bater a própria meta. Pelo total: usa o total e a projeção.",
        )
        # Vigência da ação: base do ritmo (dias úteis decorridos/restantes, esperado hoje, projeção)
        cam_vig = arquivos.get(camp)
        ref_arq = date.fromtimestamp(os.path.getmtime(cam_vig)) if cam_vig and os.path.exists(cam_vig) else date.today()
        ini_auto, fim_auto, orig_auto = vigencia_campanha(camp, ref_arq, {})
        if f"{k}_vig_auto" not in st.session_state:
            st.session_state[f"{k}_vig_auto"] = True
        c_v1, c_v2, c_v3 = st.columns([1.7, 1.3, 1.3], vertical_alignment="bottom")
        with c_v1:
            vig_auto = st.checkbox(
                f"Vigência automática ({ini_auto.strftime('%d/%m/%Y')} a {fim_auto.strftime('%d/%m/%Y')}, "
                f"{ORIGENS_VIGENCIA[orig_auto]})", key=f"{k}_vig_auto",
                help="Período da ação usado no ritmo: dias úteis decorridos e restantes, esperado hoje e projeção. "
                     "Desmarque para definir outras datas (ex.: campanha de dois meses ou que começa no meio do mês).")
        vig_ini, vig_fim = ini_auto, fim_auto
        if not vig_auto:
            for suf, padrao in (("ini", ini_auto), ("fim", fim_auto)):
                if not isinstance(st.session_state.get(f"{k}_vig_{suf}"), date):
                    st.session_state[f"{k}_vig_{suf}"] = padrao
            with c_v2:
                vig_ini = st.date_input("Início da vigência", key=f"{k}_vig_ini", format="DD/MM/YYYY")
            with c_v3:
                vig_fim = st.date_input("Fim da vigência", key=f"{k}_vig_fim", format="DD/MM/YYYY")
            if vig_ini and vig_fim and vig_ini > vig_fim:
                st.warning("O início da vigência está depois do fim; ajuste as datas.")
            elif st.session_state.get(f"{k}_vig_origem") == "ia":
                st.caption("Datas sugeridas pela IA a partir da mecânica.")

    with tab_regra:
        renderizar_secao_regra(k, camp, cols_camp, arquivos, df_banco, configs.get(camp, _config_padrao_vazia()))

    c_s1, c_s2, c_s3, c_s4 = st.columns([1.3, 2.2, 1.1, 1.6], vertical_alignment="bottom")
    with c_s1:
        if st.button("💾 Salvar", type="primary", use_container_width=True, key=f"{k}_salvar"):
            novo = {
                "gerencias": list(gers_sel),
                "equipes_por_gerencia": {
                    g: st.session_state.get(f"{k}_eq_{normalizar_texto(g)}", [])
                    for g in gers_sel
                    if st.session_state.get(f"{k}_eq_{normalizar_texto(g)}")
                },
                "insight": {"modo": modo, "col_a": col_a, "col_b": col_b, "indicadores": cfg_ind_widget},
                "ocultar_zerados": bool(oz),
                "col_zerados": cz,
                "incluir_mecanica": bool(mec),
                "modelo_padrao": modelo_padrao,
                "premiar_gestores": bool(premiar_gestores),
                "somar_gestores": bool(somar_gestores),
                "premia_por": premia_por,
                "unidade": (unidade_ind or "").strip(),
                "vigencia": ({} if vig_auto or not (vig_ini and vig_fim) or vig_ini > vig_fim else
                             {"inicio": vig_ini.isoformat(), "fim": vig_fim.isoformat(),
                              "origem": st.session_state.get(f"{k}_vig_origem", "manual")}),
                "regra": _regra_dos_widgets(k),
                "origem": "manual",
                "revisar": False,
                "atualizado_em": datetime.now().strftime("%Y-%m-%d %H:%M"),
            }
            salvar_config_campanha(camp, novo)
            st.session_state[f"{k}_init"] = False
            st.session_state["cfg_msg"] = f"Configuração de '{camp}' salva."
            st.rerun()
    outras = [c for c in lista if c != camp]
    with c_s2:
        origem_copia = st.selectbox("Copiar de outra campanha:", options=outras, key=f"{k}_copia_sel") if outras else None
    with c_s3:
        if outras and st.button("📋 Copiar", use_container_width=True, key=f"{k}_copiar"):
            st.session_state["cfg_carregar_de"] = (camp, configs[origem_copia])
            st.rerun()
    with c_s4:
        if st.button("↺ Sugestão automática", use_container_width=True, key=f"{k}_sugestao",
                     help="Recarrega a sugestão pela matriz de indústrias e regras antigas (só salva ao clicar em Salvar)."):
            st.session_state["cfg_carregar_de"] = (camp, _config_campanha_sugerida(camp, gerencias))
            st.rerun()
    st.caption("Copiar e Sugestão só preenchem a tela: a configuração muda apenas ao clicar em **Salvar**.")
    _indicador_nao_salvo(k, area_nao_salvo)


_BOTOES_CFG = ("_salvar", "_copiar", "_sugestao", "_rg_deduzir", "_rg_usar")


def _assinatura_widgets(k):
    """Valores atuais dos campos desta campanha na tela (para saber se há algo não salvo)."""
    out = {}
    for chave, valor in st.session_state.items():
        chave = str(chave)
        if not chave.startswith(f"{k}_") or chave.endswith(_BOTOES_CFG) or chave.endswith(
                ("_init", "_snap", "_snap_pend", "_pendente", "_par_pendente", "_rg_sugestao", "_copia_sel")):
            continue
        out[chave] = repr(valor)
    return out


def _indicador_nao_salvo(k, area):
    """Mostra '● Alterações não salvas' quando os campos diferem do que estava salvo ao abrir a campanha."""
    atual = _assinatura_widgets(k)
    if st.session_state.pop(f"{k}_snap_pend", False) or f"{k}_snap" not in st.session_state:
        st.session_state[f"{k}_snap"] = atual  # primeira tela completa depois de carregar/salvar
        return
    base = st.session_state[f"{k}_snap"]
    mudou = sorted(c for c in set(atual) | set(base) if atual.get(c) != base.get(c))
    if mudou:
        area.warning("● **Alterações não salvas** nesta campanha. Clique em **💾 Salvar** (no fim da tela) para "
                     "confirmar ou troque de campanha para descartar.")


def _renderizar_calendario_geral():
    st.subheader("📅 Dias sem expediente (vale para todas as campanhas)")
    st.caption(
        "Férias coletivas, pontos facultativos e feriados municipais em que a operação para. "
        "Esses dias saem da conta de dias úteis (ritmo, projeção e 'quanto vender por dia'). "
        "Feriados nacionais e do RJ já são descontados automaticamente."
    )
    dados_cfg = _carregar_config_campanhas()
    periodos = list(dados_cfg.get("dias_sem_expediente") or [])
    if periodos:
        for i_p, p_se in enumerate(sorted(periodos, key=lambda x: x.get("inicio", ""))):
            c_p1, c_p2 = st.columns([4.5, 1.0], vertical_alignment="center")
            with c_p1:
                ini_txt = date.fromisoformat(p_se["inicio"]).strftime("%d/%m/%Y")
                fim_txt = date.fromisoformat(p_se.get("fim") or p_se["inicio"]).strftime("%d/%m/%Y")
                st.markdown(f"**{ini_txt} a {fim_txt}** — {p_se.get('descricao') or 'sem descrição'}")
            with c_p2:
                if st.button("Remover", key=f"se_rem_{i_p}_{p_se['inicio']}", use_container_width=True):
                    dados_cfg["dias_sem_expediente"] = [x for x in periodos if x is not p_se and x != p_se]
                    _salvar_config_campanhas(dados_cfg)
                    st.session_state["cfg_msg"] = "Período removido."
                    st.rerun()
    else:
        st.caption("Nenhum período cadastrado.")
    c_n1, c_n2, c_n3 = st.columns([2.0, 2.4, 1.2], vertical_alignment="bottom")
    with c_n1:
        intervalo = st.date_input("Período (início e fim):", value=(), format="DD/MM/YYYY", key="se_novo_intervalo")
    with c_n2:
        descricao_se = st.text_input("Descrição:", placeholder="Ex.: Férias coletivas", key="se_nova_desc")
    with c_n3:
        if st.button("➕ Adicionar", use_container_width=True, key="se_add"):
            if isinstance(intervalo, (list, tuple)) and len(intervalo) >= 1:
                ini_d = intervalo[0]
                fim_d = intervalo[1] if len(intervalo) > 1 else intervalo[0]
                dados_cfg.setdefault("dias_sem_expediente", []).append(
                    {"inicio": ini_d.isoformat(), "fim": fim_d.isoformat(), "descricao": (descricao_se or "").strip()}
                )
                _salvar_config_campanhas(dados_cfg)
                st.session_state["cfg_msg"] = f"Período {ini_d.strftime('%d/%m/%Y')} a {fim_d.strftime('%d/%m/%Y')} adicionado."
                st.rerun()
            else:
                st.warning("Escolha a data de início e de fim do período.")
    renderizar_opcao_claude()


# ==============================================================================
# ETAPA INDIVIDUAL POR GERÊNCIA DENTRO DO MODAL DE EXPORTAÇÃO (PDF / PPTX)
# ==============================================================================
def renderizar_etapa_gerencia_exportacao(
    gerencia_atual,
    lista_todas_campanhas,
    todos_arquivos,
    df_banco,
    eh_detalhado,
    formato_saida,
    sufixo_chave,
):
    """Básico: usa a configuração central (⚙️). Detalhado: ajustes valem só para este arquivo."""
    configs = obter_configs_campanhas(lista_todas_campanhas, _listar_gerencias_banco(df_banco))
    camps_cfg = [c for c in lista_todas_campanhas if gerencia_atual in configs[c]["gerencias"]]
    eqs_cfg = {
        c: configs[c]["equipes_por_gerencia"].get(gerencia_atual, [])
        for c in camps_cfg
        if configs[c]["equipes_por_gerencia"].get(gerencia_atual)
    }

    if not eh_detalhado:
        campanhas_escolhidas = list(camps_cfg)
        restricoes_ativas_pdf = dict(eqs_cfg)
        if not campanhas_escolhidas:
            renderizar_dica_contextual(
                f"Nenhuma campanha configurada para <b>{html.escape(gerencia_atual)}</b>. "
                f"Ajuste em <b>⚙️ Configurar campanhas</b> ou use o nível <b>Detalhado</b> para escolher só neste arquivo."
            )
            return
        itens = [
            html.escape(c) + (f" <i>[Equipes: {html.escape(', '.join(eqs_cfg[c]))}]</i>" if c in eqs_cfg else "")
            for c in campanhas_escolhidas
        ]
        renderizar_dica_contextual(
            f"<b>Configuração central ({len(campanhas_escolhidas)}):</b> " + " · ".join(itens),
            destaque_verde=True,
        )
        revisar = [c for c in campanhas_escolhidas if configs[c]["revisar"]]
        if revisar:
            st.caption("⚠️ Configuração ainda não conferida (herdada/sugerida): " + ", ".join(revisar))
    else:
        chave_camps = f"pdf_camps_{sufixo_chave}"
        if chave_camps not in st.session_state:
            st.session_state[chave_camps] = list(camps_cfg)
        campanhas_escolhidas = st.multiselect(
            f"Campanhas para {gerencia_atual} (só neste arquivo):",
            options=lista_todas_campanhas,
            placeholder="Selecione as campanhas...",
            key=chave_camps,
        )
        restricoes_ativas_pdf = {}
        eqs_ger = _equipes_da_gerencia_banco(df_banco, gerencia_atual)
        if campanhas_escolhidas and eqs_ger:
            with st.expander("Equipes por campanha (vazio = todas)", expanded=bool(eqs_cfg)):
                for c in campanhas_escolhidas:
                    chave_eq = f"pdf_eqc_{sufixo_chave}_{normalizar_texto(c)}"
                    if chave_eq not in st.session_state:
                        st.session_state[chave_eq] = [
                            e for e in configs.get(c, {}).get("equipes_por_gerencia", {}).get(gerencia_atual, [])
                            if e in eqs_ger
                        ]
                    c_l, c_s = st.columns([2.2, 2.5], vertical_alignment="center")
                    with c_l:
                        st.markdown(f"**{c}**")
                    with c_s:
                        sel = st.multiselect(
                            f"Equipes {c}:", options=eqs_ger, placeholder="Todas as equipes",
                            key=chave_eq, label_visibility="collapsed",
                        )
                    if sel:
                        restricoes_ativas_pdf[c] = sel

    # Mecânica e zerados: configuração de cada campanha (Básico) ou ajuste deste arquivo (Detalhado)
    mecanica_por_camp = {c: configs.get(c, {}).get("incluir_mecanica", True) for c in campanhas_escolhidas}
    ocultar_zerados_pdf = True
    col_zerados_escolhida = OPCAO_ULTIMA_COL_ZERADOS
    overrides_zerados_por_camp = {
        c: (configs[c]["col_zerados"] if configs[c]["ocultar_zerados"] else OPCAO_NAO_OCULTAR_CONFIG)
        for c in campanhas_escolhidas if c in configs
    }
    alertas_zerados = False

    if eh_detalhado:
        incluir_mec_global = st.checkbox(
            "Incluir página/slide da Mecânica", value=True, key=f"pdf_mec_{sufixo_chave}"
        )
        mecanica_por_camp = {c: incluir_mec_global for c in campanhas_escolhidas}
        usar_zero_config = st.checkbox(
            "Ocultar zerados conforme a configuração de cada campanha",
            value=True, key=f"pdf_zcfg_{sufixo_chave}",
        )
        if not usar_zero_config:
            ocultar_zerados_pdf, col_zerados_escolhida, overrides_zerados_por_camp = renderizar_seletor_zerados_com_excecoes(
                campanhas_escolhidas=campanhas_escolhidas,
                todos_arquivos=todos_arquivos,
                df_banco=df_banco,
                chave_chk=f"pdf_zero_{sufixo_chave}",
                chave_sel=f"pdf_colzero_{sufixo_chave}",
                prefixo_exc=f"pdf_exc_{sufixo_chave}",
            )
            alertas_zerados = True

    OPCAO_ULTIMA_COL = OPCAO_ULTIMA_COL_ZERADOS
    eq_escolhidas = []
    cat_escolhidas = []
    vend_escolhidos = []
    ordenar_por_maior = True
    incluir_capa = len(campanhas_escolhidas) > 1
    apenas_vendedores_total_pdf = True
    obs_gerais = ""

    if eh_detalhado:
        st.divider()
        st.markdown("**Filtros Avançados desta Gerência:**")
        df_banco_ger = df_banco.copy()
        if not df_banco_ger.empty and "GERENCIA_MASTER" in df_banco_ger.columns:
            df_banco_ger = df_banco_ger[df_banco_ger["GERENCIA_MASTER"].fillna("").astype(str).str.strip() == gerencia_atual]

        col_d1, col_d2 = st.columns(2)
        with col_d1:
            eq_opcoes = sorted([v for v in df_banco_ger["EQUIPE_MASTER"].dropna().astype(str).str.strip().unique() if v and v != "-"]) if not df_banco_ger.empty and "EQUIPE_MASTER" in df_banco_ger.columns else []
            eq_escolhidas = st.multiselect("Filtrar Equipe(s) (global):", options=eq_opcoes, placeholder="Todas as equipes", key=f"pdf_eq_{sufixo_chave}")
            if eq_escolhidas and not df_banco_ger.empty:
                df_banco_ger = df_banco_ger[df_banco_ger["EQUIPE_MASTER"].fillna("").astype(str).str.strip().isin(eq_escolhidas)]

            cat_opcoes = sorted([v for v in df_banco_ger["CATEGORIA_MASTER"].dropna().astype(str).str.strip().unique() if v and v != "-"]) if not df_banco_ger.empty and "CATEGORIA_MASTER" in df_banco_ger.columns else []
            cat_escolhidas = st.multiselect("Filtrar Categoria(s):", options=cat_opcoes, placeholder="Todas as categorias", key=f"pdf_cat_{sufixo_chave}")
            if cat_escolhidas and not df_banco_ger.empty:
                df_banco_ger = df_banco_ger[df_banco_ger["CATEGORIA_MASTER"].fillna("").astype(str).str.strip().isin(cat_escolhidas)]

        with col_d2:
            vend_opcoes = sorted([
                extrair_nome_pessoa_limpo(v)
                for v in df_banco_ger["VENDEDOR_MASTER"].dropna().astype(str).str.strip().unique()
                if v and v != "-"
            ]) if not df_banco_ger.empty and "VENDEDOR_MASTER" in df_banco_ger.columns else []
            vend_escolhidos = st.multiselect("Filtrar Vendedor(es):", options=vend_opcoes, placeholder="Todos os vendedores", key=f"pdf_vend_{sufixo_chave}")
            if eq_escolhidas or cat_escolhidas:
                renderizar_dica_contextual(f"<b>{len(vend_opcoes)}</b> vendedor(es) disponíveis dentro do recorte acima.")

            ordenar_por_maior = st.checkbox("Ordenar resultados do maior para o menor", value=True, key=f"pdf_ord_{sufixo_chave}")
            apenas_vendedores_total_pdf = st.checkbox(
                "Excluir Gerentes/Supervisores do TOTAL",
                value=True,
                key=f"pdf_gestao_{sufixo_chave}",
                help="Evita que os consolidados de Gerentes e Supervisores inflem a linha TOTAL.",
            )

        col_d3, col_d4 = st.columns([1, 2])
        with col_d3:
            incluir_capa = st.checkbox("Incluir índice/capa", value=(len(campanhas_escolhidas) > 1), key=f"pdf_capa_{sufixo_chave}")
        with col_d4:
            obs_gerais = st.text_input("Observação geral no arquivo (opcional):", placeholder="Ex.: Parcial fechada até ontem...", key=f"pdf_obs_{sufixo_chave}")

    if not campanhas_escolhidas:
        return

    pacotes = []
    avisos = []

    resumo_filtros_lista = [f"Gerência: {gerencia_atual}"]
    if eq_escolhidas:
        resumo_filtros_lista.append(f"Equipe: {', '.join(eq_escolhidas)}")
    if cat_escolhidas:
        resumo_filtros_lista.append(f"Categ: {', '.join(cat_escolhidas)}")
    resumo_filtros_str = " | ".join(resumo_filtros_lista)

    with st.spinner(f"Montando arquivos de {gerencia_atual}..."):
        for nome_camp in campanhas_escolhidas:
            cam_arq = todos_arquivos.get(nome_camp)
            if not cam_arq or not os.path.exists(cam_arq):
                avisos.append(f"'{nome_camp}' ignorada (arquivo não encontrado).")
                continue
            mt = os.path.getmtime(cam_arq)

            df_res, _, _, err = ler_campanha_dinamica(cam_arq, mt)
            if err or df_res.empty:
                avisos.append(f"'{nome_camp}' ignorada ({err or 'sem dados válidos'}).")
                continue

            df_enr, anc = enriquecer_com_banco(df_res, df_banco, nome_camp)
            n_gestao_calc = int(df_enr.attrs.get("linhas_gestao_calculadas", 0))

            if "GERENCIA" in df_enr.columns:
                df_enr = df_enr[df_enr["GERENCIA"].fillna("").astype(str).str.strip() == gerencia_atual]

            eqs_camp_especificas = restricoes_ativas_pdf.get(nome_camp, [])
            if eqs_camp_especificas and "EQUIPE" in df_enr.columns:
                df_enr = df_enr[df_enr["EQUIPE"].fillna("").astype(str).str.strip().isin(eqs_camp_especificas)]

            if eq_escolhidas and "EQUIPE" in df_enr.columns:
                df_enr = df_enr[df_enr["EQUIPE"].fillna("").astype(str).str.strip().isin(eq_escolhidas)]
            if cat_escolhidas and "CATEGORIA" in df_enr.columns:
                df_enr = df_enr[df_enr["CATEGORIA"].fillna("").astype(str).str.strip().isin(cat_escolhidas)]
            if vend_escolhidos and "VENDEDOR" in df_enr.columns:
                df_enr = df_enr[df_enr["VENDEDOR"].apply(extrair_nome_pessoa_limpo).isin(vend_escolhidos)]

            cols_din = [c for c in df_enr.columns if c not in anc]
            cols_num = [c for c in cols_din if extrair_serie_numerica(df_enr[c]).notna().any()]

            alerta_estrutura = ""
            col_ref_usada = None

            if ocultar_zerados_pdf and cols_num:
                regra_camp = overrides_zerados_por_camp.get(nome_camp, col_zerados_escolhida)

                if regra_camp == OPCAO_NAO_OCULTAR_CONFIG:
                    pass
                elif regra_camp == "(Não ocultar zerados nesta campanha)":
                    alerta_estrutura = (
                        f"Esta campanha nao possui '{col_zerados_escolhida}' - exibindo todos os participantes."
                    )
                elif regra_camp in (OPCAO_ULTIMA_COL, OPCAO_ZERADOS_ANTIGA):
                    df_enr = df_enr[_mascara_nao_zerado(df_enr, regra_camp, cols_num)]
                    if nome_camp in overrides_zerados_por_camp:
                        alerta_estrutura = (
                            f"Campanha sem '{col_zerados_escolhida}' - ocultadas só as linhas sem nenhum valor."
                        )
                elif regra_camp in cols_num:
                    col_ref_usada = regra_camp
                    s_ref = extrair_serie_numerica(df_enr[col_ref_usada]).fillna(0.0)
                    df_enr = df_enr[s_ref != 0.0]
                    if nome_camp in overrides_zerados_por_camp:
                        alerta_estrutura = (
                            f"Campanha sem '{col_zerados_escolhida}' - zerados filtrados exclusivamente por '{col_ref_usada}'."
                        )
            if not alertas_zerados:
                alerta_estrutura = ""
            if n_gestao_calc:
                alerta_estrutura = (alerta_estrutura + " | " if alerta_estrutura else "") + "Linhas de Gerente/Supervisor sem valores na planilha foram calculadas pela soma dos vendedores."

            if df_enr.empty:
                avisos.append(f"'{nome_camp}' não possui registros para {gerencia_atual} com os filtros aplicados.")
                continue

            if ordenar_por_maior and cols_num:
                col_ord = col_ref_usada if (col_ref_usada and col_ref_usada in cols_num) else cols_num[-1]
                df_enr = df_enr.assign(_ord=extrair_serie_numerica(df_enr[col_ord])).sort_values(
                    by="_ord", ascending=False, na_position="last"
                ).drop(columns=["_ord"])

            ord_cols = list(dict.fromkeys([c for c in anc if c in df_enr.columns] + cols_din))
            df_tab = df_enr[ord_cols].copy()

            linha_tot = calcular_linha_totais(
                df_enr, "TOTAL", cols_num, ord_cols, apenas_vendedores=apenas_vendedores_total_pdf
            )
            df_tab_com_total = pd.concat([df_tab, pd.DataFrame([linha_tot])], ignore_index=True)
            df_tab_fmt = formatar_valores_df(df_tab_com_total, cols_num, df_enr)

            cor_camp = identificar_cor_marca(nome_camp)
            cor_tx_camp = calcular_contraste_texto(cor_camp)
            incluir_mec_camp = mecanica_por_camp.get(nome_camp, True)
            _, _, imgs_mec = extrair_imagens_mecanica(cam_arq, mt) if incluir_mec_camp else (False, "", [])

            qtd_vendedores_reais = int(mascara_apenas_vendedores(df_enr).sum())
            pacotes.append({
                "titulo": nome_camp,
                "df_formatado": df_tab_fmt,
                "cor_fundo": cor_camp,
                "cor_texto": cor_tx_camp,
                "regras": obs_gerais,
                "imagens_mecanica": imgs_mec,
                "qtd_registros": qtd_vendedores_reais if apenas_vendedores_total_pdf else len(df_enr),
                "alerta_estrutura": alerta_estrutura,
                "equipes_restritas": eqs_camp_especificas,
            })

    for av in avisos:
        st.caption(f"Aviso: {av}")

    if not pacotes:
        st.error(f"Nenhuma campanha possui dados para **{gerencia_atual}** com os filtros atuais.")
        return

    nome_arq_limpo = re.sub(r"[^\w\-]+", "_", gerencia_atual.strip())
    data_str = datetime.now().strftime("%d-%m-%Y")
    titulo_geral_arq = f"Campanhas Trade - {gerencia_atual}"
    sufixo_qtd = f"{len(pacotes)} campanha{'s' if len(pacotes) > 1 else ''}"

    quer_pdf = formato_saida in ("PDF", "Ambos (PDF + PPT)")
    quer_pptx = formato_saida in ("PowerPoint (PPT)", "Ambos (PDF + PPT)")

    if quer_pdf and quer_pptx:
        col_dl1, col_dl2 = st.columns(2)
    else:
        col_dl1 = st.container()
        col_dl2 = None

    if quer_pdf:
        pdf_bytes = gerar_pdf_consolidado(
            pacotes_campanhas=pacotes,
            titulo_geral=titulo_geral_arq,
            filtros_resumo=resumo_filtros_str,
            incluir_capa=incluir_capa,
        )
        with col_dl1:
            st.download_button(
                label=f"⬇️ Baixar PDF — {gerencia_atual} ({sufixo_qtd})",
                data=pdf_bytes,
                file_name=f"Campanhas_{nome_arq_limpo}_{data_str}.pdf",
                mime="application/pdf",
                type="primary",
                use_container_width=True,
                key=f"dl_pdf_{sufixo_chave}",
            )

    if quer_pptx:
        pptx_bytes = gerar_pptx_consolidado(
            pacotes_campanhas=pacotes,
            titulo_geral=titulo_geral_arq,
            filtros_resumo=resumo_filtros_str,
            incluir_capa=incluir_capa,
        )
        alvo_col = col_dl2 if col_dl2 is not None else col_dl1
        with alvo_col:
            st.download_button(
                label=f"⬇️ Baixar PPT — {gerencia_atual} ({sufixo_qtd})",
                data=pptx_bytes,
                file_name=f"Campanhas_{nome_arq_limpo}_{data_str}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
                key=f"dl_pptx_{sufixo_chave}",
            )

# ==============================================================================
# MODAL INTUITIVO DE EXPORTAÇÃO CONSOLIDADA (PDF E/OU POWERPOINT POR GERÊNCIA)
# ==============================================================================
@st.dialog("Exportar Caderno Consolidado (PDF / PPT)", width="large")
def abrir_modal_exportacao_pdf(
    campanha_atual,
    todos_arquivos,
    df_banco,
    gerencias_tela_atual,
):
    lista_todas_campanhas = list(todos_arquivos.keys())

    gerencias_set = set(GERENCIAS_POR_INDUSTRIA.keys())
    if not df_banco.empty and "GERENCIA_MASTER" in df_banco.columns:
        for g in df_banco["GERENCIA_MASTER"].dropna().astype(str).str.strip().unique():
            if g and g != "-":
                gerencias_set.add(g)
    todas_gerencias = sorted(list(gerencias_set))

    configs_pdf = obter_configs_campanhas(lista_todas_campanhas, _listar_gerencias_banco(df_banco))
    ind_atual = campanha_atual
    ger_sugeridas_campanha = [g for g in configs_pdf.get(campanha_atual, {}).get("gerencias", []) if g in todas_gerencias]

    col_top1, col_top2, col_top3 = st.columns([2.2, 1.3, 1.1], vertical_alignment="bottom")
    with col_top1:
        gerencias_escolhidas = st.multiselect(
            "Passo 1 — Qual(is) Gerência(s) você quer exportar?",
            options=todas_gerencias,
            placeholder="Escolha uma ou mais gerências...",
            key="modal_pdf_gerencias",
        )
    with col_top2:
        formato_saida = st.selectbox(
            "Formato do arquivo:",
            options=["PDF", "PowerPoint (PPT)", "Ambos (PDF + PPT)"],
            key="modal_pdf_formato",
        )
    with col_top3:
        modo_filtro = st.radio(
            "Nível de filtro:",
            options=["Básico", "Detalhado"],
            help="Básico: usa a configuração central (⚙️). Detalhado: ajustes valem só para este arquivo.",
            horizontal=True,
            key="modal_pdf_modo",
        )
    eh_detalhado = modo_filtro == "Detalhado"

    if not gerencias_escolhidas:
        partes_dica = []
        if gerencias_tela_atual:
            partes_dica.append(f"Filtro ativo na tela: <b>{', '.join(html.escape(g) for g in gerencias_tela_atual)}</b>")
        if ind_atual and ger_sugeridas_campanha:
            partes_dica.append(
                f"Sugestão para <b>{html.escape(ind_atual)}</b>: <b>{', '.join(html.escape(g) for g in ger_sugeridas_campanha)}</b>"
            )
        texto_vazio = " · ".join(partes_dica) if partes_dica else "Selecione acima as gerências para ver as campanhas recomendadas."
        renderizar_dica_contextual(texto_vazio)
        return
    else:
        resumo_etapas = [
            f"<b>{html.escape(g)}</b> ({sum(1 for c in lista_todas_campanhas if g in configs_pdf[c]['gerencias'])} camp. configuradas)"
            for g in gerencias_escolhidas
        ]
        qtd_arqs = len(gerencias_escolhidas)
        renderizar_dica_contextual(
            f"Gerando para <b>{qtd_arqs} gerência{'s' if qtd_arqs > 1 else ''}</b> em <b>{html.escape(formato_saida)}</b>: "
            + " · ".join(resumo_etapas)
        )

    st.divider()

    if len(gerencias_escolhidas) == 1:
        ger_unica = gerencias_escolhidas[0]
        st.subheader(f"Etapa Única · {ger_unica}")
        renderizar_etapa_gerencia_exportacao(
            gerencia_atual=ger_unica,
            lista_todas_campanhas=lista_todas_campanhas,
            todos_arquivos=todos_arquivos,
            df_banco=df_banco,
            eh_detalhado=eh_detalhado,
            formato_saida=formato_saida,
            sufixo_chave=f"single_{normalizar_texto(ger_unica)}",
        )
    else:
        nomes_abas = [f"Etapa {i + 1}: {g}" for i, g in enumerate(gerencias_escolhidas)]
        abas = st.tabs(nomes_abas)

        for i, (aba_ui, ger_item) in enumerate(zip(abas, gerencias_escolhidas)):
            with aba_ui:
                renderizar_etapa_gerencia_exportacao(
                    gerencia_atual=ger_item,
                    lista_todas_campanhas=lista_todas_campanhas,
                    todos_arquivos=todos_arquivos,
                    df_banco=df_banco,
                    eh_detalhado=eh_detalhado,
                    formato_saida=formato_saida,
                    sufixo_chave=f"step_{i}_{normalizar_texto(ger_item)}",
                )

# ==============================================================================
# CENTRAL DEDICADA DE DISPARO DE E-MAILS POR HIERARQUIA E REGIONAL
# - Padrão: configuração central (⚙️ Configurar campanhas).
# - "Ajustes só para este envio": muda apenas este disparo, não salva nada.
# ==============================================================================
def _renderizar_ajuste_campanhas_gerencia(gerencia, configs, camps_cfg, lista_todas_campanhas, df_banco):
    sufixo = normalizar_texto(gerencia)
    chave_camps = f"env_camps_{sufixo}"
    if chave_camps not in st.session_state:
        st.session_state[chave_camps] = list(camps_cfg)
    camps_sel = st.multiselect(
        f"Campanhas para {gerencia} (só neste envio):",
        options=lista_todas_campanhas,
        placeholder="Selecione as campanhas...",
        key=chave_camps,
    )
    eqs_ger = _equipes_da_gerencia_banco(df_banco, gerencia)
    eq_map = {}
    if camps_sel and eqs_ger:
        st.caption("Equipes por campanha (vazio = todas as equipes da gerência):")
        for c in camps_sel:
            chave_eq = f"env_eq_{sufixo}_{normalizar_texto(c)}"
            if chave_eq not in st.session_state:
                st.session_state[chave_eq] = [
                    e for e in configs.get(c, {}).get("equipes_por_gerencia", {}).get(gerencia, []) if e in eqs_ger
                ]
            c_l, c_s = st.columns([2.2, 2.5], vertical_alignment="center")
            with c_l:
                st.markdown(f"**{c}**")
            with c_s:
                sel = st.multiselect(
                    f"Equipes {c}:", options=eqs_ger, placeholder="Todas as equipes",
                    key=chave_eq, label_visibility="collapsed",
                )
            if sel:
                eq_map[c] = sel
    return camps_sel, eq_map


@st.dialog("Central de Disparos de E-mail — Distribuidora Exemplo", width="large")
def abrir_modal_disparo_emails(
    campanha_atual,
    todos_arquivos,
    df_banco,
    gerencias_tela_atual,
):
    if df_banco.empty or "EMAIL_MASTER" not in df_banco.columns:
        st.error(
            "A coluna **'E_mail'** (Coluna H) não foi encontrada no `Banco Vendedores.xlsx`. "
            "Verifique o arquivo base e clique em **Atualizar Tudo** na barra lateral."
        )
        return

    df_contatos = df_banco.copy()
    df_contatos = df_contatos[df_contatos["EMAIL_MASTER"].fillna("").astype(str).str.contains("@")]
    if df_contatos.empty:
        st.warning("Nenhum e-mail válido (contendo '@') encontrado na coluna E_mail do Banco Vendedores.")
        return

    df_contatos["PAPEL"] = [
        classificar_papel_hierarquico(c, n)
        for c, n in zip(df_contatos.get("CATEGORIA_MASTER", ""), df_contatos.get("VENDEDOR_MASTER", ""))
    ]
    df_contatos = df_contatos[df_contatos["PAPEL"].isin(["GERENTE", "SUPERVISOR", "VENDEDOR"])].copy()

    lista_todas_campanhas = list(todos_arquivos.keys())
    todas_gerencias = sorted([g for g in df_contatos["GERENCIA_MASTER"].dropna().unique() if g and g != "-"])
    configs = obter_configs_campanhas(lista_todas_campanhas, _listar_gerencias_banco(df_banco))

    col_e1, col_e2, col_e3 = st.columns([1.8, 1.5, 1.3], vertical_alignment="bottom")

    with col_e1:
        gerencias_alvo = st.multiselect(
            "1. Gerência(s) / Regional(is):",
            options=todas_gerencias,
            default=[g for g in gerencias_tela_atual if g in todas_gerencias],
            placeholder="Escolha uma ou mais gerências...",
            key="mail_gerencias",
        )

    with col_e2:
        papeis_opcoes = ["GERENTE", "SUPERVISOR", "VENDEDOR"]
        papeis_escolhidos = st.multiselect(
            "2. Quem deve receber?",
            options=papeis_opcoes,
            default=["GERENTE", "SUPERVISOR"],
            format_func=lambda p: {"GERENTE": "Gerentes", "SUPERVISOR": "Supervisores", "VENDEDOR": "Vendedores / RCAs"}[p],
            key="mail_papeis",
        )

    with col_e3:
        formato_anexo = st.selectbox(
            "3. Formato do envio:",
            options=[
                "PDF Anexo",
                "PowerPoint (PPT) Anexo",
                "Tabela direto no corpo (sem anexo)",
            ],
            index=0,
            key="mail_formato",
        )

    if not gerencias_alvo:
        gers_camp = [g for g in configs.get(campanha_atual, {}).get("gerencias", []) if g in todas_gerencias]
        texto_vazio = (
            f"Pela configuração, <b>{html.escape(campanha_atual)}</b> vai para: "
            f"<b>{', '.join(html.escape(g) for g in gers_camp)}</b>"
            if gers_camp
            else "Selecione acima a(s) gerência(s) para montar os envios."
        )
        renderizar_dica_contextual(texto_vazio)
        return

    if not papeis_escolhidos:
        st.info("Selecione ao menos um nível hierárquico em **Quem deve receber?**.")
        return

    st.divider()
    st.markdown("**Campanhas de cada gerência** (padrão: ⚙️ Configurar campanhas)")

    camps_cfg_por_ger = {
        g: [c for c in lista_todas_campanhas if g in configs[c]["gerencias"]] for g in gerencias_alvo
    }

    ajuste_envio = st.toggle(
        "Ajustes só para este envio (não altera a configuração central)",
        key="env_ajuste_on",
    )

    mapa_campanhas_por_gerencia = {}
    mapa_equipes_por_gerencia_campanha = {}

    if not ajuste_envio:
        for g in gerencias_alvo:
            camps = camps_cfg_por_ger[g]
            eq_map = {
                c: configs[c]["equipes_por_gerencia"].get(g, [])
                for c in camps
                if configs[c]["equipes_por_gerencia"].get(g)
            }
            mapa_campanhas_por_gerencia[g] = camps
            mapa_equipes_por_gerencia_campanha[g] = eq_map
            if camps:
                itens = [
                    html.escape(c) + (f" <i>[Equipes: {html.escape(', '.join(eq_map[c]))}]</i>" if c in eq_map else "")
                    for c in camps
                ]
                renderizar_dica_contextual(
                    f"<b>{html.escape(g)}</b> ({len(camps)}): " + " · ".join(itens), destaque_verde=True
                )
            else:
                renderizar_dica_contextual(
                    f"<b>{html.escape(g)}</b>: nenhuma campanha configurada. "
                    f"Ajuste em <b>⚙️ Configurar campanhas</b> ou ligue os ajustes deste envio."
                )
        revisar = sorted({c for camps in mapa_campanhas_por_gerencia.values() for c in camps if configs[c]["revisar"]})
        if revisar:
            st.caption("⚠️ Configuração ainda não conferida (herdada/sugerida): " + ", ".join(revisar))
    else:
        if st.button("↺ Voltar à configuração central", key="env_reset"):
            for chave in [x for x in list(st.session_state.keys()) if str(x).startswith("env_")]:
                del st.session_state[chave]
            st.session_state["reabrir_modal_email"] = True
            st.rerun()
        if len(gerencias_alvo) == 1:
            g = gerencias_alvo[0]
            camps_sel, eq_map = _renderizar_ajuste_campanhas_gerencia(
                g, configs, camps_cfg_por_ger[g], lista_todas_campanhas, df_banco
            )
            mapa_campanhas_por_gerencia[g] = camps_sel
            mapa_equipes_por_gerencia_campanha[g] = eq_map
        else:
            abas_ger = st.tabs(list(gerencias_alvo))
            for aba_g, g in zip(abas_ger, gerencias_alvo):
                with aba_g:
                    camps_sel, eq_map = _renderizar_ajuste_campanhas_gerencia(
                        g, configs, camps_cfg_por_ger[g], lista_todas_campanhas, df_banco
                    )
                    mapa_campanhas_por_gerencia[g] = camps_sel
                    mapa_equipes_por_gerencia_campanha[g] = eq_map

    if not any(mapa_campanhas_por_gerencia.values()):
        st.warning("Nenhuma campanha para as gerências escolhidas. Configure em ⚙️ ou ligue os ajustes deste envio.")
        return

    todas_camps_unicas = list(dict.fromkeys([c for lista in mapa_campanhas_por_gerencia.values() for c in lista]))

    # Visão de cada campanha: configuração central; editável só neste envio
    insight_por_camp = {c: dict(configs.get(c, _config_padrao_vazia())["insight"]) for c in todas_camps_unicas}
    zerados_por_camp = {
        c: (configs.get(c, _config_padrao_vazia())["ocultar_zerados"], configs.get(c, _config_padrao_vazia())["col_zerados"])
        for c in todas_camps_unicas
    }
    mecanica_por_camp = {c: configs.get(c, _config_padrao_vazia())["incluir_mecanica"] for c in todas_camps_unicas}

    if ajuste_envio:
        _, mapa_metricas_env, _ = mapear_metricas_por_campanha(todas_camps_unicas, todos_arquivos, df_banco)
        with st.container(border=True):
            st.markdown("**Visão de cada campanha neste envio:**")
            st.caption("Análise · coluna principal · comparar com · ocultar zerados · coluna de zerados · mecânica no anexo")
            for c in todas_camps_unicas:
                cfg_c = configs.get(c, _config_padrao_vazia())
                cols_c = mapa_metricas_env.get(c, [])
                kc = f"env_cfg_{normalizar_texto(c)}"
                if f"{kc}_m" not in st.session_state:
                    st.session_state[f"{kc}_m"] = cfg_c["insight"]["modo"]
                    st.session_state[f"{kc}_oz"] = cfg_c["ocultar_zerados"]
                    st.session_state[f"{kc}_mec"] = cfg_c["incluir_mecanica"]
                st.markdown(f"**{c}**")
                c1, c2, c3, c4, c5, c6 = st.columns([1.8, 1.3, 1.3, 0.9, 1.4, 0.9], vertical_alignment="center")
                with c1:
                    modo_c = st.selectbox("Análise", MODOS_INSIGHT, key=f"{kc}_m", label_visibility="collapsed")
                col_a_c, col_b_c = "", ""
                if modo_c != MODOS_INSIGHT[0] and cols_c:
                    if st.session_state.get(f"{kc}_a") not in cols_c:
                        st.session_state[f"{kc}_a"] = cfg_c["insight"]["col_a"] if cfg_c["insight"]["col_a"] in cols_c else cols_c[-1]
                    with c2:
                        col_a_c = st.selectbox("Coluna A", cols_c, key=f"{kc}_a", label_visibility="collapsed")
                    if modo_c == MODOS_INSIGHT[1]:
                        ops_b = [x for x in cols_c if x != col_a_c]
                        if ops_b:
                            if st.session_state.get(f"{kc}_b") not in ops_b:
                                st.session_state[f"{kc}_b"] = cfg_c["insight"]["col_b"] if cfg_c["insight"]["col_b"] in ops_b else ops_b[0]
                            with c3:
                                col_b_c = st.selectbox("Coluna B", ops_b, key=f"{kc}_b", label_visibility="collapsed")
                with c4:
                    oz_c = st.checkbox("Zerados", key=f"{kc}_oz", help="Ocultar vendedores zerados")
                cz_c = OPCAO_ULTIMA_COL_ZERADOS
                if oz_c:
                    opcoes_z = [OPCAO_ULTIMA_COL_ZERADOS] + cols_c
                    if st.session_state.get(f"{kc}_cz") not in opcoes_z:
                        st.session_state[f"{kc}_cz"] = cfg_c["col_zerados"] if cfg_c["col_zerados"] in opcoes_z else OPCAO_ULTIMA_COL_ZERADOS
                    with c5:
                        cz_c = st.selectbox("Coluna zerados", opcoes_z, key=f"{kc}_cz", label_visibility="collapsed")
                with c6:
                    mec_c = st.checkbox("Mecânica", key=f"{kc}_mec")
                insight_por_camp[c] = {**insight_por_camp.get(c, {}), "modo": modo_c, "col_a": col_a_c, "col_b": col_b_c}
                zerados_por_camp[c] = (bool(oz_c), cz_c)
                mecanica_por_camp[c] = bool(mec_c)

    overrides_zero_mail = {
        c: (cz if oz else OPCAO_NAO_OCULTAR_CONFIG) for c, (oz, cz) in zerados_por_camp.items()
    }

    df_contatos = df_contatos[
        df_contatos["GERENCIA_MASTER"].isin(gerencias_alvo) & df_contatos["PAPEL"].isin(papeis_escolhidos)
    ].copy()

    with st.expander("Refinar equipes (global) ou destinatários específicos (opcional)", expanded=False):
        col_ref1, col_ref2 = st.columns(2)
        with col_ref1:
            eqs_disp = sorted([e for e in df_contatos["EQUIPE_MASTER"].dropna().unique() if e and e != "-"])
            eqs_mail = st.multiselect("Filtrar Equipe(s):", options=eqs_disp, placeholder="Todas", key="mail_equipes")
            if eqs_mail:
                df_contatos = df_contatos[df_contatos["EQUIPE_MASTER"].isin(eqs_mail)]

        with col_ref2:
            nomes_disp = sorted([
                f"{extrair_nome_pessoa_limpo(r['VENDEDOR_MASTER'])} ({r['PAPEL']} · {r['EQUIPE_MASTER']})"
                for _, r in df_contatos.iterrows()
            ])
            dest_especificos = st.multiselect(
                "Selecionar pessoas específicas:",
                options=nomes_disp,
                placeholder="Todos do recorte acima",
                key="mail_pessoas",
            )
            if dest_especificos:
                df_contatos = df_contatos[
                    df_contatos.apply(
                        lambda r: f"{extrair_nome_pessoa_limpo(r['VENDEDOR_MASTER'])} ({r['PAPEL']} · {r['EQUIPE_MASTER']})" in dest_especificos,
                        axis=1,
                    )
                ]

    destinatarios_lista = []
    emails_vistos = set()
    for _, r in df_contatos.iterrows():
        em = str(r.get("EMAIL_MASTER", "")).strip()
        if not em or "@" not in em or em.lower() in emails_vistos:
            continue
        emails_vistos.add(em.lower())
        destinatarios_lista.append({
            "cod": str(r.get("COD", "")).strip(),
            "nome": str(r.get("VENDEDOR_MASTER", "")).strip(),
            "nome_limpo": extrair_nome_pessoa_limpo(r.get("VENDEDOR_MASTER", "")),
            "papel": r["PAPEL"],
            "gerencia": str(r.get("GERENCIA_MASTER", "")).strip(),
            "equipe": str(r.get("EQUIPE_MASTER", "")).strip(),
            "email": em,
        })

    qtd_ger = sum(1 for d in destinatarios_lista if d["papel"] == "GERENTE")
    qtd_sup = sum(1 for d in destinatarios_lista if d["papel"] == "SUPERVISOR")
    qtd_ven = sum(1 for d in destinatarios_lista if d["papel"] == "VENDEDOR")

    renderizar_dica_contextual(
        f"<b>{len(destinatarios_lista)} destinatário(s) na fila:</b> "
        f"{qtd_ger} Gerente(s) · {qtd_sup} Supervisor(es) · {qtd_ven} Vendedor(es). "
        f"<i>Cada pessoa receberá apenas os dados do seu escopo e das campanhas/equipes elegíveis.</i>",
        destaque_verde=len(destinatarios_lista) > 0,
    )

    if not destinatarios_lista:
        st.warning("Nenhum destinatário com e-mail válido encontrado para esse filtro.")
        return

    st.divider()
    col_t1, col_t2 = st.columns([2.2, 1.3], vertical_alignment="bottom")

    padroes_cfg = {configs.get(c, _config_padrao_vazia()).get("modelo_padrao", "parcial") for c in todas_camps_unicas}
    if "mail_modelo_insight" not in st.session_state:
        st.session_state["mail_modelo_insight"] = padroes_cfg.pop() if len(padroes_cfg) == 1 else "parcial"
    with col_t1:
        modelo_escolhido = st.selectbox(
            "4. Momento da campanha (texto + insight):",
            options=list(MODELOS_INSIGHT_EMAIL.keys()),
            format_func=lambda m: MODELOS_INSIGHT_EMAIL[m],
            key="mail_modelo_insight",
            help="Muda o texto de abertura e o tipo de insight. Para enviar só os insights, apague o texto abaixo.",
        )
    with col_t2:
        incluir_insights = st.checkbox(
            "Gerar insights automáticos no corpo",
            value=True,
            key="mail_insights_chk",
            help="Analisa os números de cada destinatário e insere destaques personalizados.",
        )

    config_insights_final = {
        "modo": MODOS_INSIGHT[0],
        "col_a": "",
        "col_b": "",
        "overrides_camp": insight_por_camp,
    }

    usar_ia_envio = False
    nivel_ia_envio = "baixo"
    if incluir_insights and IA_NOS_INSIGHTS:
        prov_ativo, _, mod_ativo = obter_credencial_ia_ativa()
        if not prov_ativo:
            st.checkbox(
                "Usar IA nos insights de Gerentes/Supervisores", value=False, disabled=True, key="mail_usar_ia_off",
                help="IA indisponível: a chave não foi encontrada. Crie a variável de ambiente GEMINI_API_KEY "
                     "(setx GEMINI_API_KEY \"sua-chave\") e reabra o terminal/VS Code antes de rodar o Streamlit.",
            )
            st.caption("IA indisponível: chave GEMINI_API_KEY não encontrada nas variáveis de ambiente.")
        if prov_ativo:
            usar_ia_envio = st.checkbox(
                "Usar IA nos insights de Gerentes/Supervisores",
                value=False,
                key="mail_usar_ia",
                help="Lê a mecânica de cada campanha, aplica as faixas de premiação e redige o texto com IA. "
                     "Desmarcado: todos recebem o insight calculado. Vendedores nunca recebem conteúdo de IA.",
            )
            if usar_ia_envio:
                if st.session_state.get("mail_nivel_ia") not in NIVEIS_IA:
                    st.session_state["mail_nivel_ia"] = st.session_state.get("pag_nivel_ia", "baixo") \
                        if st.session_state.get("pag_nivel_ia") in NIVEIS_IA else "baixo"
                nivel_ia_envio = st.selectbox(
                    "Nível da IA:", options=list(NIVEIS_IA.keys()), format_func=lambda n: NIVEIS_IA[n],
                    key="mail_nivel_ia",
                    help="Baixo: redige os destaques calculados. Médio: fatos extras + 3 prioridades da semana. "
                         "Alto: + mecânica e tabela completa; a IA combina fatos e o sistema escreve os números. "
                         "Cada nível tem cache próprio. O gasto vale por destinatário.",
                )
                nomes_prov = {"openai": "OpenAI GPT", "gemini": "Google Gemini", "claude": "Anthropic Claude"}
                renderizar_dica_contextual(
                    f"IA ligada neste envio (<b>{nomes_prov.get(prov_ativo, prov_ativo)} · {mod_ativo}</b>): "
                    f"só para <b>Gerentes e Supervisores</b>. Vendedores recebem o insight calculado.",
                    destaque_verde=True,
                )

    mensagem_editada = st.text_area(
        "Texto do e-mail (editável):",
        value=TEXTOS_MODELO[modelo_escolhido],
        height=90,
        key=f"mail_txt_{modelo_escolhido}",
    )

    def _montar_pacote(dest):
        return preparar_pacote_email_destinatario(
            destinatario=dest,
            campanhas_elegiveis_gerencia=mapa_campanhas_por_gerencia.get(dest["gerencia"], []),
            todos_arquivos=todos_arquivos,
            df_banco=df_banco,
            incluir_mecanica=True,
            ocultar_zerados=True,
            col_zerados_principal=OPCAO_ULTIMA_COL_ZERADOS,
            overrides_zerados_camp=overrides_zero_mail,
            apenas_vendedores_total=True,
            formato_anexo=formato_anexo,
            mensagem_base=mensagem_editada,
            incluir_insights=incluir_insights,
            config_insights=config_insights_final,
            equipes_por_campanha=mapa_equipes_por_gerencia_campanha.get(dest["gerencia"], {}),
            alertas_zerados=False,
            mecanica_por_campanha=mecanica_por_camp,
            usar_ia=usar_ia_envio,
            modelo_insight=modelo_escolhido,
            nivel_ia=nivel_ia_envio,
        )

    st.divider()
    st.markdown("**Pré-visualização antes do envio (selecione um destinatário para conferir):**")

    opcoes_preview = [
        f"{d['nome_limpo']} ({d['papel']} · {d['gerencia']} · {d['email']})"
        for d in destinatarios_lista
    ]
    idx_preview = st.selectbox(
        "Destinatário para pré-visualizar:",
        options=range(len(destinatarios_lista)),
        format_func=lambda i: opcoes_preview[i],
        label_visibility="collapsed",
        key="mail_preview_sel",
    )

    dest_preview = destinatarios_lista[idx_preview]
    st.session_state["_ia_status_ultimo"] = None
    pacote_preview = _montar_pacote(dest_preview)

    if pacote_preview:
        status_ia = st.session_state.get("_ia_status_ultimo")
        if status_ia and dest_preview["papel"] in ("GERENTE", "SUPERVISOR"):
            if status_ia["origem"] == "padrao":
                st.warning(f"Insights: {status_ia['detalhe']}")
            else:
                st.caption(f"Insights IA: {status_ia['detalhe']}")
        st.caption(
            f"**Para:** `{dest_preview['email']}` · **Assunto:** `{pacote_preview['assunto']}`"
            + (f" · **Anexo:** `{pacote_preview['nome_anexo']}`" if pacote_preview["nome_anexo"] else "")
        )
        components.html(pacote_preview["corpo_html"], height=350, scrolling=True)

        if pacote_preview["bytes_anexo"]:
            st.download_button(
                label=f"⬇️ Baixar Anexo de Teste ({pacote_preview['nome_anexo']})",
                data=pacote_preview["bytes_anexo"],
                file_name=pacote_preview["nome_anexo"],
                mime=pacote_preview["mime_anexo"],
                key="mail_dl_teste",
            )
    else:
        st.info(f"**{dest_preview['nome_limpo']}** não possui registros elegíveis nas campanhas/equipes selecionadas para **{dest_preview['gerencia']}**.")

    st.divider()
    if not OUTLOOK_DISPONIVEL:
        st.warning(
            "Para abrir ou disparar os e-mails diretamente pelo **Outlook** com 1 clique, "
            "instale o pacote `pywin32` no terminal (`pip install pywin32`) e reinicie o painel."
        )

    col_act1, col_act2 = st.columns(2)
    with col_act1:
        btn_rascunho = st.button(
            f"📝 Abrir Rascunhos no Outlook ({len(destinatarios_lista)})",
            use_container_width=True,
            disabled=not OUTLOOK_DISPONIVEL,
            help="Abre cada e-mail já preenchido com texto, insights e anexo no seu Outlook para você revisar.",
        )
    with col_act2:
        btn_enviar_direto = st.button(
            f"🚀 Enviar Todos Agora via Outlook ({len(destinatarios_lista)})",
            type="primary",
            use_container_width=True,
            disabled=not OUTLOOK_DISPONIVEL,
            help="Dispara automaticamente todos os e-mails personalizados pelo seu Outlook.",
        )

    if btn_rascunho or btn_enviar_direto:
        modo = "enviar" if btn_enviar_direto else "rascunho"
        pacotes_prontos = []
        sem_dados = []
        contagem_ia = {"cache": 0, "nova": 0, "padrao": 0}

        with st.spinner("Gerando anexos personalizados e insights para cada destinatário..."):
            for dest in destinatarios_lista:
                if not mapa_campanhas_por_gerencia.get(dest["gerencia"]):
                    sem_dados.append(dest["nome_limpo"])
                    continue
                st.session_state["_ia_status_ultimo"] = None
                pac_item = _montar_pacote(dest)
                status_item = st.session_state.get("_ia_status_ultimo")
                if status_item and dest["papel"] in ("GERENTE", "SUPERVISOR"):
                    contagem_ia[status_item["origem"]] = contagem_ia.get(status_item["origem"], 0) + 1
                if pac_item:
                    pacotes_prontos.append(pac_item)
                else:
                    sem_dados.append(dest["nome_limpo"])

        if not pacotes_prontos:
            st.error("Nenhum destinatário possuía dados válidos nas campanhas/equipes selecionadas para envio.")
        else:
            qtd_ok, lista_erros = disparar_via_outlook(pacotes_prontos, modo_envio=modo)
            if qtd_ok > 0:
                acao_txt = "enviado(s)" if modo == "enviar" else "aberto(s) no Outlook para revisão"
                st.success(f"**{qtd_ok} e-mail(s)** {acao_txt} com sucesso!")
            if sem_dados:
                st.caption(f"Ignorados por não terem dados nas campanhas/equipes elegíveis: {', '.join(sem_dados[:10])}")
            for er in lista_erros:
                st.error(er)
            if any(contagem_ia.values()):
                st.caption(
                    f"Insights IA (Gerentes/Supervisores): {contagem_ia['nova']} gerado(s) agora · "
                    f"{contagem_ia['cache']} reaproveitado(s) sem gasto de tokens · "
                    f"{contagem_ia['padrao']} no insight padronizado."
                )

# ==============================================================================
# INSIGHTS E ALERTAS NA PÁGINA DA CAMPANHA
# ==============================================================================
def _html_itens_insight(itens):
    estilo_li = "margin-bottom:6px; color:inherit; font-size:14px; line-height:1.45;"
    return (
        '<ul style="margin:0; padding-left:18px;">'
        + "".join(_li_insight(i, estilo_li) for i in itens)
        + "</ul>"
    )


def calcular_alertas_conferencia(pac):
    """Compara a linha consolidada de cada gerente/supervisor (quando > 0) com a soma dos vendedores do grupo.
    Usado só na página da campanha (não vai para e-mail)."""
    df_c = pac.get("df_completo")
    df_v = pac.get("df_bruto_vendedores")
    cols_num = pac.get("cols_num", [])
    if df_c is None or df_c.empty or df_v is None or df_v.empty:
        return []
    col_meta_alerta, col_real = _detectar_colunas_meta_realizado(df_v, cols_num)
    if not col_real or col_real not in df_c.columns:
        return []
    meta_c = (extrair_serie_numerica(df_c[col_meta_alerta]).fillna(0.0) if col_meta_alerta and col_meta_alerta in df_c.columns
              else None)
    tipo_real = tipo_coluna(col_real, df_v[col_real])
    unidade = _rotulo_unidade(col_real)

    cats = df_c["CATEGORIA"] if "CATEGORIA" in df_c.columns else pd.Series([""] * len(df_c), index=df_c.index)
    noms = df_c["VENDEDOR"] if "VENDEDOR" in df_c.columns else pd.Series([""] * len(df_c), index=df_c.index)
    papeis = pd.Series([classificar_papel_hierarquico(c, n) for c, n in zip(cats, noms)], index=df_c.index)
    real = extrair_serie_numerica(df_c[col_real]).fillna(0.0)

    alertas = []
    for nivel, col_grupo, rotulo in (("GERENTE", "GERENCIA", "Gerência"), ("SUPERVISOR", "EQUIPE", "Equipe")):
        if col_grupo not in df_c.columns:
            continue
        grupos = df_c[col_grupo].fillna("").astype(str).str.strip()
        for g in sorted(set(grupos[papeis == nivel])):
            if not g:
                continue
            no_grupo = grupos == g
            # max: duas linhas de gestão no mesmo grupo não somam em dobro
            consolidado = float(real[no_grupo & (papeis == nivel)].max())
            if consolidado <= 0:
                continue
            soma_vend = float(real[no_grupo & (papeis == "VENDEDOR")].sum())
            if soma_vend > 0 and consolidado < 0.8 * soma_vend:
                continue  # valor bem abaixo da equipe = venda própria do gestor, não é consolidado
            diff = consolidado - soma_vend
            if abs(diff) < 0.5:
                continue
            txt = (
                f"**{rotulo} {g}:** a linha de {nivel.lower()} mostra {_fmt_qtd(consolidado, tipo_real, unidade)} "
                f"e a soma dos vendedores {_fmt_qtd(soma_vend, tipo_real, unidade)} "
                f"(diferença de {_fmt_qtd(diff, tipo_real, unidade)})."
            )
            apoio = float(real[no_grupo & (papeis == "APOIO")].sum())
            if apoio:
                txt += f" Linhas de apoio (interno/compras) somam {_fmt_qtd(apoio, tipo_real, unidade)}."
            if diff > 0 and meta_c is not None:
                n_sem_meta = int((no_grupo & (papeis == "VENDEDOR") & (meta_c <= 0)).sum())
                if n_sem_meta:
                    txt += (f" Há {n_sem_meta} vendedor(es) sem meta neste grupo: se a planilha zera o realizado de "
                            "quem não tem meta, a diferença costuma vir deles.")
                elif soma_vend == 0:
                    txt += " Os vendedores do grupo estão zerados: o valor da linha de gestão pode ser venda própria."
            alertas.append({"tipo": "soma", "chave": f"soma|{nivel}|{g}", "valor": f"{consolidado:.2f}|{soma_vend:.2f}",
                            "texto": txt})
    # Prêmio já lançado na planilha com a Meta Distribuidora ainda não batida
    try:
        col_p = _col_premio_vendedor(cols_num)
        if col_p and col_p in df_v.columns and _gatilho_pendente(pac):
            premios = extrair_serie_numerica(df_v[col_p]).fillna(0.0)
            if premios.sum() > 0:
                alertas.insert(0, {"tipo": "premio", "chave": "premio|distribuidora",
                                   "valor": f"{float(premios.sum()):.2f}|{int((premios > 0).sum())}", "texto": (
                    f"**Prêmio x Meta Distribuidora:** a planilha já mostra {_fmt_rs(float(premios.sum()))} de prêmio para "
                    f"{int((premios > 0).sum())} vendedor(es), mas a Meta Distribuidora ainda não foi batida. Se a mecânica "
                    "condiciona o prêmio ao gatilho, confira a fórmula da coluna de premiação.")})
    except Exception:
        pass
    try:
        al_sm = _alerta_sem_meta(pac)
        if al_sm:
            pos = 1 if alertas and alertas[0]["tipo"] == "premio" else 0
            alertas.insert(pos, al_sm)
    except Exception:
        pass
    return alertas


def _alerta_sem_meta(pac):
    """Aviso de vendedores da configuração com meta 0 na planilha (base: todos da campanha, não o filtro da tela)."""
    base_df = pac.get("df_ranking")
    if base_df is None or getattr(base_df, "empty", True):
        base_df = pac.get("df_bruto_vendedores")
    if base_df is None or base_df.empty:
        return None
    bm = _base_modelo({"titulo": pac.get("titulo", ""), "df_bruto_vendedores": base_df, "df_completo": base_df,
                       "cols_num": pac.get("cols_num", [])}, None)
    if not bm or bm["meta_tot"] <= 0:
        return None
    b = bm["base"]
    sem = b[(b["_meta"] <= 0) & (~b["_vago"])]
    if sem.empty:
        return None
    if "EQUIPE" in base_df.columns:
        eqs = base_df.loc[sem.index, "EQUIPE"].fillna("").astype(str).str.strip().replace("", "Sem equipe").value_counts()
        det = " · ".join(f"{html.escape(str(e))}: {int(n)}" for e, n in eqs.head(6).items())
    else:
        det = ""
    return {"tipo": "sem_meta", "chave": "sem_meta", "valor": str(len(sem)), "texto": (
        f"**Vendedores sem meta:** {len(sem)} participante(s) da configuração estão com meta 0 na planilha"
        + (f" ({det})" if det else "") + ". Se não participam desta campanha, restrinja as equipes na ⚙️ "
        "(👥 Participantes); se participam, falta a meta deles na base da planilha.")}


def _sem_meta_ignorado(pac):
    try:
        al = _alerta_sem_meta(pac)
        return bool(al) and _alertas_ignorados(pac.get("titulo", "")).get(al["chave"]) == al["valor"]
    except Exception:
        return False


def _alertas_ignorados(campanha):
    return dict((_carregar_config_campanhas().get("alertas_ignorados") or {}).get(campanha) or {})


def _ignorar_alerta(campanha, chave, valor, ignorar=True):
    dados = _carregar_config_campanhas()
    ign = dados.setdefault("alertas_ignorados", {})
    camp = ign.setdefault(campanha, {})
    if ignorar:
        camp[chave] = valor
    else:
        camp.pop(chave, None)
    # limpa campanhas que não existem mais (planilhas de meses anteriores)
    for nome in [n for n in ign if n not in dados["campanhas"] and n != campanha]:
        ign.pop(nome, None)
    _salvar_config_campanhas(dados)


def renderizar_alertas_conferencia(alertas, campanha):
    """Botão recolhido '⚠️ Alertas de conferência (N)'. Alerta ignorado só volta se o número mudar."""
    if not alertas:
        return
    ign = _alertas_ignorados(campanha)
    ativos = [a for a in alertas if ign.get(a["chave"]) != a["valor"]]
    ignorados = [a for a in alertas if ign.get(a["chave"]) == a["valor"]]
    if not ativos and not ignorados:
        return
    rot_tipo = {"premio": "de prêmio", "sem_meta": "de meta", "soma": "de soma"}
    partes = [f"{sum(1 for a in ativos if a['tipo'] == t)} {r}" for t, r in rot_tipo.items()
              if any(a["tipo"] == t for a in ativos)]
    rotulo = (f"⚠️ Alertas de conferência ({', '.join(partes)})" if ativos
              else f"Alertas de conferência: {len(ignorados)} ignorado(s)")
    h = _hash_texto(campanha)[:8]
    with st.expander(rotulo, expanded=False):
        st.caption("Só aparecem aqui na página (nunca vão por e-mail). \"Ignorar\" esconde o alerta enquanto o número "
                   "for o mesmo; se a diferença mudar, ele volta.")
        for i, a in enumerate(ativos):
            c1, c2 = st.columns([6, 1], vertical_alignment="center")
            with c1:
                (st.error if a["tipo"] == "premio" else st.warning)(a["texto"])
            with c2:
                if st.button("Ignorar", key=f"alig_{h}_{i}", use_container_width=True):
                    _ignorar_alerta(campanha, a["chave"], a["valor"])
                    st.rerun()
        if ignorados:
            if st.toggle(f"{len(ignorados)} ignorado(s) · mostrar", key=f"alig_mostrar_{h}"):
                for i, a in enumerate(ignorados):
                    c1, c2 = st.columns([6, 1], vertical_alignment="center")
                    c1.caption(a["texto"].replace("**", ""))
                    if c2.button("Voltar a exibir", key=f"alig_volta_{h}_{i}", use_container_width=True):
                        _ignorar_alerta(campanha, a["chave"], a["valor"], ignorar=False)
                        st.rerun()


VISOES_INSIGHT_PAGINA = {
    "AUTO": "Automático (pelos filtros)",
    "TRADE": "Trade",
    "GERENTE": "Gerente",
    "SUPERVISOR": "Supervisor",
    "VENDEDOR": "Vendedor",
}
# visão -> (coluna de filtro exigida, rótulo do filtro)
REQUISITO_VISAO = {"GERENTE": ("GERENCIA", "gerência"), "SUPERVISOR": ("EQUIPE", "equipe"), "VENDEDOR": ("VENDEDOR", "vendedor")}


def _pendencia_visao(visao, filtros):
    """Texto do que falta escolher na barra lateral para a visão funcionar (ou '' se está ok)."""
    req = REQUISITO_VISAO.get(visao)
    if not req:
        return ""
    col, rot = req
    qtd = len((filtros or {}).get(col) or [])
    if qtd == 1:
        return ""
    return (f"Escolha 1 {rot} no filtro abaixo para ver a visão {VISOES_INSIGHT_PAGINA[visao]}."
            if qtd == 0 else f"A visão {VISOES_INSIGHT_PAGINA[visao]} usa 1 {rot} por vez: deixe só 1 selecionado(a).")


def _nivel_visao_pagina(df_vend):
    """Define o nível do insight pela visão filtrada: Trade > Gerência > Equipe > Vendedor."""
    def unicos(col):
        if col not in df_vend.columns:
            return []
        return sorted(v for v in df_vend[col].fillna("").astype(str).str.strip().unique() if v)
    gers, eqs, vends = unicos("GERENCIA"), unicos("EQUIPE"), unicos("VENDEDOR")
    if len(gers) > 1:
        return "TRADE", f"Visão Trade — compilado de {len(gers)} gerências"
    if len(eqs) > 1:
        return "GERENTE", f"Visão da gerência {gers[0]}" if gers else "Visão por equipes"
    if len(vends) > 1:
        return "SUPERVISOR", f"Visão da equipe {eqs[0]}" if eqs else "Visão da equipe"
    return "SUPERVISOR", f"Visão individual — {extrair_nome_pessoa_limpo(vends[0])}" if vends else "Visão individual"


def renderizar_card_meta_distribuidora(pac, cfg_ind=None):
    """Cartão visual da Meta Distribuidora (gatilho) na página da campanha."""
    invalidos = [g for g in (pac.get("gatilho") or []) if g.get("invalido")]
    if invalidos:
        st.warning(f"🎯 A aba \"{invalidos[0].get('aba', 'Meta Distribuidora')}\" foi encontrada, mas não achei nela um valor de "
                   "meta. Coloque um rótulo \"Meta\" (e \"Realizado\") com o número ao lado ou embaixo.")
    gats = _gatilhos_resolvidos(pac, _base_modelo(pac, cfg_ind)) if pac.get("gatilho") else []
    if not gats:
        return
    du_total, du_dec, du_rest, frac = _ritmo_info(pac.get("data_base"))
    bm_card = _base_modelo(pac, cfg_ind)
    tem_meta_ind = bool(bm_card) and not bm_card["com_meta"].empty
    rodape = ("Sem o gatilho, ninguém recebe, mesmo quem bater a meta individual." if tem_meta_ind
              else "Esta campanha não tem meta individual: o prêmio de todos depende desta meta da Distribuidora.")
    blocos = []
    for g in gats:
        fq = g["fq"]
        amostra = fq(1.0)
        if "R$" in amostra:
            fq_dia = fq
        else:
            unidade = amostra.replace("1", "", 1).strip()
            fq_dia = lambda v, u=unidade: f"{_fmt_pct_1(v)[:-1]} {u}".strip()
        proj = g["pct"] / frac if 0 < frac < 1 else None
        if g["batido"]:
            cor, fundo, status = "#15803d", "rgba(22,163,74,.12)", "✅ Batida"
        elif proj is not None and proj >= 100:
            cor, fundo, status = "#15803d", "rgba(22,163,74,.12)", "🟢 No ritmo"
        elif proj is not None and proj >= 85:
            cor, fundo, status = "#b45309", "rgba(217,119,6,.14)", "🟡 Atenção"
        else:
            cor, fundo, status = "#b91c1c", "rgba(220,38,38,.12)", "🔴 Fora do ritmo"
        larg = min(max(g["pct"], 0.0), 100.0)
        marcador = ""
        if 0 < frac < 1 and not g["batido"]:
            pos = frac * 100
            marcador = (f"<div title='Onde deveria estar hoje pelo calendário' style='position:absolute;left:{pos:.1f}%;"
                        f"top:-4px;bottom:-4px;width:2px;background:#64748b;border-radius:1px'></div>"
                        f"<div style='position:absolute;left:{pos:.1f}%;top:14px;transform:translateX(-50%);"
                        f"font-size:11px;color:#64748b;white-space:nowrap'>esperado hoje {_fmt_pct_1(pos)}</div>")

        def stat(rotulo, valor):
            return (f"<div style='flex:1;min-width:120px'><div style='font-size:11px;color:#64748b;text-transform:uppercase;"
                    f"letter-spacing:.04em'>{rotulo}</div><div style='font-size:16px;font-weight:600'>{valor}</div></div>")

        if g["batido"]:
            stats = stat("Realizado", fq(g["real"])) + stat("Meta", fq(g["meta"])) + stat("Situação", "Prêmios liberados")
        else:
            stats = stat("Faltam", fq(g["gap"]))
            if du_rest > 0:
                stats += stat(f"Por dia útil ({du_rest} restantes)", fq_dia(g["gap"] / du_rest))
            if proj is not None:
                stats += stat("Projeção no ritmo atual", _fmt_pct_1(proj))
        rot_ind = f" · {html.escape(g['indicador'])}" if g.get("indicador") else ""
        aviso = ("<div style='font-size:12px;color:#b45309;margin-top:6px'>⚠️ Realizado vazio na aba: calculado pelo "
                 "portal com a soma do ACOMP. Confira.</div>") if g.get("calculado") else ""
        blocos.append(f"""
<div style="border:1px solid rgba(100,116,139,.25);border-left:5px solid {cor};border-radius:10px;padding:14px 18px;margin:4px 0 10px 0">
  <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap">
    <div style="font-weight:700;font-size:15px">🎯 Meta Distribuidora{rot_ind}
      <span style="font-weight:400;font-size:12px;color:#64748b">&nbsp;gatilho para liberar os prêmios</span></div>
    <span style="background:{fundo};color:{cor};font-weight:600;font-size:12px;padding:3px 10px;border-radius:999px">{status}</span>
  </div>
  <div style="display:flex;align-items:baseline;gap:10px;margin:10px 0 6px 0">
    <span style="font-size:30px;font-weight:700;color:{cor};line-height:1">{_fmt_pct_1(g['pct'])}</span>
    <span style="font-size:14px;color:#64748b">{fq(g['real'])} de {fq(g['meta'])}</span>
  </div>
  <div style="position:relative;height:10px;background:rgba(100,116,139,.18);border-radius:999px;margin:6px 0 26px 0">
    <div style="width:{larg:.1f}%;height:100%;background:{cor};border-radius:999px"></div>
    {marcador}
  </div>
  <div style="display:flex;gap:16px;flex-wrap:wrap">{stats}</div>
  <div style="font-size:12px;color:#64748b;margin-top:8px">{rodape}</div>
  {aviso}
</div>""")
    st.markdown("".join(blocos), unsafe_allow_html=True)


def _etiqueta(txt, fundo="#eef2f7", cor="#334155", dica=""):
    t = f" title='{html.escape(dica, quote=True)}'" if dica else ""
    return (f"<span{t} style='display:inline-block;background:{fundo};color:{cor};padding:4px 10px;border-radius:999px;"
            f"font-size:12px;margin:6px 6px 0 0;{'cursor:help;' if dica else ''}'>{html.escape(txt)}</span>")


def _html_etiquetas_pagina(nome_camp, mtime_arq):
    cab = st.session_state.get("_cab_pagina") or {}
    if cab.get("campanha") != nome_camp:
        return _etiqueta(f"Planilha de {datetime.fromtimestamp(mtime_arq).strftime('%d/%m, %H:%M')}")
    partes = []
    sit = str((cab.get("linha") or {}).get("sit") or "")
    if sit and sit != "Sem meta identificada":
        cores = {"✅": ("#e7f6ec", "#17643a"), "🟢": ("#e7f6ec", "#17643a"), "🟡": ("#fff4e5", "#8a4b00"),
                 "🔴": ("#fdecee", "#7a1820")}
        f_, c_ = cores.get(sit[:1], ("#eef2f7", "#334155"))
        partes.append(_etiqueta(sit.split(" · ")[0], f_, c_, sit))
    partes.append(_etiqueta(cab.get("vig", ""), dica=cab.get("vig_det", "")))
    gat = str((cab.get("linha") or {}).get("gat") or "-")
    if gat != "-":
        partes.append(_etiqueta(f"🎯 Distribuidora {gat}", "#fff4e5", "#8a4b00", "Meta Distribuidora (gatilho para liberar os prêmios)"))
    regra = _normalizar_regra(cab.get("regra"))
    if regra["tipo"] == "planilha":
        partes.append(_etiqueta("Regra: só a planilha", dica="Sem regra de premiação no portal (⚙️ → 🏆 Regra)."))
    else:
        conf = {"confirmada": " ✓", "sugerida_ia": " (sugestão da IA, não confirmada)"}.get(regra["status"], "")
        partes.append(_etiqueta(f"Regra: {TIPOS_REGRA.get(regra['tipo'], regra['tipo']).split(' (')[0]}{conf}",
                                dica=_descrever_regra(regra)))
    partes.append(_etiqueta(f"Planilha de {datetime.fromtimestamp(mtime_arq).strftime('%d/%m, %H:%M')}"))
    return "<div>" + "".join(partes) + "</div>"


def renderizar_insights_pagina(nome_camp, df_view, ancoras_view, imagens_mecanica, mtime_arquivo, cor_marca, df_banco,
                               filtros_ativos=None, visao="AUTO", gatilho=None, df_ranking=None):
    if df_view is None or df_view.empty:
        return
    pendencia = _pendencia_visao(visao, filtros_ativos)
    if pendencia:
        with st.container(border=True):
            st.markdown(f"**Destaques da campanha · Visão {html.escape(VISOES_INSIGHT_PAGINA.get(visao, ''))}**")
            st.info(pendencia)
        return
    cols_din = [c for c in df_view.columns if c not in ancoras_view]
    cols_num = [c for c in cols_din if extrair_serie_numerica(df_view[c]).notna().any()]
    cfg = obter_configs_campanhas([nome_camp], _listar_gerencias_banco(df_banco)).get(nome_camp, _config_padrao_vazia())
    # Insight padrão = só cálculo (a mecânica lida por IA entra apenas no botão "Insight com IA")
    regras = None

    # Mesmo recorte da configuração central (⚙️): gerências/equipes elegíveis e regra de zerados
    n_calc_origem = int(df_view.attrs.get("linhas_gestao_calculadas", 0)) if hasattr(df_view, "attrs") else 0
    recorte_cfg = []
    if cfg["gerencias"] and "GERENCIA" in df_view.columns:
        ger_col = df_view["GERENCIA"].fillna("").astype(str).str.strip()
        eq_col = (df_view["EQUIPE"].fillna("").astype(str).str.strip()
                  if "EQUIPE" in df_view.columns else pd.Series([""] * len(df_view), index=df_view.index))
        mascara = ger_col.isin(cfg["gerencias"])
        for ger_r, eqs_r in cfg["equipes_por_gerencia"].items():
            mascara &= ~((ger_col == ger_r) & ~eq_col.isin(eqs_r))
        df_view = df_view[mascara]
        recorte_cfg.append("gerências/equipes elegíveis")
    if df_view.empty:
        st.info("Nenhum registro de vendedor dentro do recorte da configuração desta campanha (⚙️).")
        return

    pac = {
        "titulo": nome_camp,
        "df_bruto_vendedores": filtrar_base_para_totais(df_view, apenas_vendedores=True),
        "df_completo": df_view,
        "cols_num": cols_num,
        "regras_mecanica": regras,
        "data_base": data_base_campanha(nome_camp, date.fromtimestamp(mtime_arquivo), cfg),
        "cor_fundo": cor_marca,
        "premiar_gestores": cfg.get("premiar_gestores", False),
        "gatilho": gatilho or [],
        "_premia": cfg.get("premia_por", "vendedor"),
        "_unidade": cfg.get("unidade", ""),
        "regra": _normalizar_regra(cfg.get("regra")),
        "df_ranking": df_ranking if df_ranking is not None else filtrar_base_para_totais(df_view, apenas_vendedores=True),
    }
    chave_modelo = f"pag_modelo_{_hash_texto(nome_camp)[:10]}"
    if chave_modelo not in st.session_state:
        st.session_state[chave_modelo] = cfg.get("modelo_padrao", "parcial")
    modelo_pag = st.session_state[chave_modelo]
    cfg_ins = {"modo": MODOS_INSIGHT[0], "col_a": "", "col_b": "", "overrides_camp": {nome_camp: cfg["insight"]}}
    nome_visao = ""
    if visao in (None, "", "AUTO"):
        papel_visao, rotulo_visao = _nivel_visao_pagina(pac["df_bruto_vendedores"])
    else:
        papel_visao = visao
        sel = (filtros_ativos or {}).get(REQUISITO_VISAO[visao][0]) if visao in REQUISITO_VISAO else None
        alvo = sel[0] if sel else ""
        if visao == "TRADE":
            rotulo_visao = "Visão Trade"
        elif visao == "VENDEDOR":
            nome_visao = alvo
            rotulo_visao = f"Visão Vendedor — {extrair_nome_pessoa_limpo(alvo)}"
        else:
            rotulo_visao = f"Visão {VISOES_INSIGHT_PAGINA[visao]} — {alvo}"
    if papel_visao == "VENDEDOR" and pac["df_bruto_vendedores"].empty:
        with st.container(border=True):
            st.markdown(f"**Destaques da campanha · {html.escape(rotulo_visao)}**")
            st.info("A pessoa escolhida não está como vendedor nesta campanha (é gestor/apoio). "
                    "Use a visão Gerente ou Supervisor para ela.")
        return
    insights = gerar_insights_destinatario(papel_visao, nome_visao, [pac], cfg_ins, modelo=modelo_pag)
    secoes = [i for i in insights if isinstance(i, dict) and i.get("itens")]
    alertas = calcular_alertas_conferencia(pac) if papel_visao != "VENDEDOR" else []

    prov, chave_api, _ = obter_credencial_ia_ativa()
    if st.session_state.get("pag_nivel_ia") not in NIVEIS_IA:
        st.session_state["pag_nivel_ia"] = "baixo"
    nivel_pag = st.session_state["pag_nivel_ia"]
    chave_ia = f"ia_pag_{_hash_texto(nome_camp, papel_visao, modelo_pag, nivel_pag, _insights_para_texto(insights))[:16]}"

    with st.container(border=True):
        st.markdown(f"**Destaques da campanha · {html.escape(rotulo_visao)}**")
        txt_filtros = " · ".join(f"{k.capitalize()}: {', '.join(v)}" for k, v in (filtros_ativos or {}).items() if v)
        st.caption(
            "Calculado só com vendedores. "
            + (f"Filtros: {txt_filtros}." if txt_filtros else "Sem filtros: visão de toda a empresa.")
            + (f" Configuração da campanha: {', '.join(recorte_cfg)}." if recorte_cfg else "")
            + (" O nível se ajusta aos filtros da barra lateral." if visao in (None, "", "AUTO")
               else " Visão escolhida na barra lateral: é o que essa pessoa recebe no e-mail.")
        )
        ia_ativa = IA_NOS_INSIGHTS and bool(prov and chave_api and secoes and papel_visao != "VENDEDOR")
        if IA_NOS_INSIGHTS:
            c_mod, c_niv, c_btn = st.columns([2.2, 1.6, 1.3], vertical_alignment="bottom")
        else:
            c_mod, _c_vazio = st.columns([2.2, 2.9], vertical_alignment="bottom")
            c_niv = c_btn = None
        with c_mod:
            st.selectbox(
                "Momento da campanha:",
                options=list(MODELOS_INSIGHT_EMAIL.keys()),
                format_func=lambda m: MODELOS_INSIGHT_EMAIL[m],
                key=chave_modelo,
            )
        clicou_ia = False
        if IA_NOS_INSIGHTS:
          with c_niv:
            if ia_ativa:
                st.selectbox("Nível da IA:", options=list(NIVEIS_IA.keys()), format_func=lambda n: NIVEIS_IA[n],
                             key="pag_nivel_ia",
                             help="Baixo: redige os destaques calculados. Médio: fatos extras + 3 prioridades da "
                                  "semana. Alto: + mecânica e tabela completa; a IA combina fatos e o sistema "
                                  "escreve os números. Cada nível tem cache próprio.")
          with c_btn:
            if papel_visao == "VENDEDOR":
                st.button("✨ Insight com IA", key=f"btn_vend_{chave_ia}", use_container_width=True, disabled=True,
                          help="Vendedor recebe só a fórmula padrão, sem IA.")
            elif not (prov and chave_api):
                st.button(
                    "✨ Insight com IA", key=f"btn_off_{chave_ia}", use_container_width=True, disabled=True,
                    help="IA indisponível: a chave não foi encontrada. Crie a variável de ambiente GEMINI_API_KEY "
                         "(setx GEMINI_API_KEY \"sua-chave\") e reabra o terminal/VS Code antes de rodar o Streamlit.",
                )
            elif not secoes:
                st.button("✨ Insight com IA", key=f"btn_vazio_{chave_ia}", use_container_width=True, disabled=True,
                          help="Sem destaques calculados neste recorte para a IA redigir.")
            clicou_ia = ia_ativa and st.button(
                "✨ Insight com IA", key=f"btn_{chave_ia}", use_container_width=True, type="primary",
                help="Lê a mecânica (se ainda não leu esta arte), aplica as faixas e redige o texto. "
                     "Usa o cache: se os dados e a arte não mudaram, não gasta tokens de novo.")
        if IA_NOS_INSIGHTS and papel_visao == "VENDEDOR":
            st.caption("Vendedor recebe só a fórmula padrão, sem IA.")
        elif IA_NOS_INSIGHTS and not (prov and chave_api):
            st.caption("IA indisponível: chave GEMINI_API_KEY não encontrada.")
        if clicou_ia:
            with st.spinner("Lendo a mecânica e redigindo com IA..."):
                regras_ia = obter_regras_mecanica(imagens_mecanica, permitir_chamada=True) if imagens_mecanica else None
                pac_ia = dict(pac, regras_mecanica=regras_ia)
                insights_ia_base = gerar_insights_destinatario(papel_visao, "", [pac_ia], cfg_ins, modelo=modelo_pag)
                st.session_state["_ia_status_ultimo"] = None
                res = aprimorar_insights_com_ia_arquivo_gerado(papel_visao, "", [pac_ia], insights_ia_base, cfg_ins,
                                                               modelo=modelo_pag, nivel_ia=nivel_pag)
                st.session_state[chave_ia] = (res, st.session_state.get("_ia_status_ultimo"), insights_ia_base)
        st.divider()

        if not secoes:
            st.caption("Sem destaques para este modelo: a campanha não tem META e REALIZADO identificados "
                       "ou não há nada a destacar neste recorte.")
        else:
            for sec in secoes:
                st.markdown(_html_itens_insight(sec["itens"]), unsafe_allow_html=True)

        if chave_ia in st.session_state:
            res, status, base_ia = st.session_state[chave_ia]
            st.divider()
            if status and status.get("origem") in ("nova", "cache"):
                st.markdown("**✨ Insight com IA**")
                for item in res:
                    if isinstance(item, dict) and item.get("itens"):
                        st.markdown(f"*{html.escape(str(item.get('titulo', '')))}*")
                        st.markdown(_html_itens_insight(item["itens"]), unsafe_allow_html=True)
                st.caption(f"IA: {status['detalhe']}")
                ctx_fb = {"campanha": nome_camp, "visao": papel_visao, "modelo_insight": modelo_pag,
                          "nivel": nivel_pag, "detalhe_ia": status.get("detalhe", ""),
                          "autor": "Claude" if "Claude (gerado no chat" in status.get("detalhe", "") else "Gemini"}
                chave_fb = f"fb_{chave_ia}"
                if st.session_state.get(chave_fb):
                    st.caption(f"Avaliação registrada: {st.session_state[chave_fb]}. Obrigado!")
                else:
                    c_f1, c_f2, c_f3 = st.columns([0.6, 0.6, 4.0], vertical_alignment="center")
                    with c_f3:
                        coment_fb = st.text_input("Comentário (opcional):", key=f"{chave_fb}_txt",
                                                  placeholder="O que faltou ou sobrou neste insight?",
                                                  label_visibility="collapsed")
                    with c_f1:
                        if st.button("👍", key=f"{chave_fb}_up", help="Insight útil"):
                            registrar_feedback_ia("👍", ctx_fb, res, coment_fb)
                            st.session_state[chave_fb] = "👍"
                            st.rerun()
                    with c_f2:
                        if st.button("👎", key=f"{chave_fb}_down", help="Insight fraco"):
                            registrar_feedback_ia("👎", ctx_fb, res, coment_fb)
                            st.session_state[chave_fb] = "👎"
                            st.rerun()
            else:
                if status:
                    st.warning(f"IA: {status['detalhe']}")
                extras = [
                    i for sec in base_ia if isinstance(sec, dict) for i in sec.get("itens", [])
                    if re.search(r"Pela mecânica|Por faixa de premiação|Mais perto de ganhar", i)
                ]
                if extras:
                    st.markdown("**Faixas da mecânica (leitura da arte)**")
                    st.markdown(_html_itens_insight(extras), unsafe_allow_html=True)

    renderizar_card_meta_distribuidora(pac, (cfg.get("insight") or {}).get("indicadores"))
    renderizar_alertas_conferencia(alertas, nome_camp)
    ref_vig = pac.get("data_base") or date.fromtimestamp(mtime_arquivo)
    fer_mes = feriados_considerados_no_mes(ref_vig)
    try:
        import holidays as _lib_chk  # noqa: F401
        origem_fer = "nacionais + RJ"
    except Exception:
        origem_fer = "só nacionais de data fixa (instale: pip install holidays)"
    ini_v, fim_v = _periodo_ritmo(ref_vig)
    du_t, du_d = calcular_ritmo_dias_uteis(ref_vig)
    # Vigência, Distribuidora, situação e regra vão para as etiquetas do cabeçalho da página
    try:
        linha_cab = _linha_panorama(pac, (cfg.get("insight") or {}).get("indicadores"))
    except Exception:
        linha_cab = {}
    st.session_state["_cab_pagina"] = {
        "campanha": nome_camp, "linha": linha_cab, "regra": pac.get("regra"),
        "vig": (f"📅 {ini_v.strftime('%d/%m')}–{fim_v.strftime('%d/%m')} · {max(du_t - du_d, 0)} dias úteis restantes"),
        "vig_det": (f"Vigência {ORIGENS_VIGENCIA.get(getattr(ref_vig, 'vig_origem', 'mes'), 'mês da planilha')}: "
                    f"{du_d} de {du_t} dias úteis decorridos. Feriados {origem_fer}. "
                    + (f"Feriados/dias sem expediente no período: {_resumir_datas(fer_mes)}." if fer_mes
                       else "Sem feriado em dia útil no período.")),
        "mt": mtime_arquivo,
    }
    sit_vig = situacao_vigencia(ref_vig)
    if sit_vig == "antes":
        st.info(f"⏳ Esta campanha começa em {ini_v.strftime('%d/%m/%Y')}: ainda não há ritmo para calcular.")
    elif sit_vig == "encerrada":
        st.info(f"🏁 Campanha encerrada em {fim_v.strftime('%d/%m/%Y')}. Para o resultado final, use o modelo "
                "**Fechamento / Premiação**.")
    n_calc = n_calc_origem
    if n_calc:
        st.caption(f"ℹ️ {n_calc} linha(s) de Gerente/Supervisor sem valores na planilha foram calculadas pela soma dos vendedores.")


# ==============================================================================
# VISÃO "TODAS AS CAMPANHAS"
# ==============================================================================
OPCAO_TODAS_CAMPANHAS = "__TODAS__"


def _recorte_config_df(df, cfg):
    """Mantém só as gerências/equipes elegíveis da configuração (⚙️). Sem gerências configuradas: tudo."""
    if df is None or df.empty or not cfg.get("gerencias") or "GERENCIA" not in df.columns:
        return df
    ger_col = df["GERENCIA"].fillna("").astype(str).str.strip()
    eq_col = (df["EQUIPE"].fillna("").astype(str).str.strip()
              if "EQUIPE" in df.columns else pd.Series([""] * len(df), index=df.index))
    mascara = ger_col.isin(cfg["gerencias"])
    for ger_r, eqs_r in (cfg.get("equipes_por_gerencia") or {}).items():
        mascara &= ~((ger_col == ger_r) & ~eq_col.isin(eqs_r))
    out = df[mascara]
    out.attrs = dict(df.attrs)
    return out


def _limpar_selecao_multiselect(chave, opcoes):
    """Remove da seleção guardada valores que não existem nas opções atuais (troca de campanha/página)."""
    atual = st.session_state.get(chave)
    if isinstance(atual, list):
        validos = [v for v in atual if v in opcoes]
        if validos != atual:
            st.session_state[chave] = validos


def _ir_para_campanha(nome):
    st.session_state["camp_ir_para"] = nome


def _linha_panorama(pac, cfg_ind_p):
    """Uma linha do panorama (situação, total, %, projeção, gatilho). Usada no 'Todas' e no topo da página."""
    bm = _base_modelo(pac, cfg_ind_p)
    _, _, _, frac = _ritmo_info(pac["data_base"])
    gats = _gatilhos_resolvidos(pac, bm) if pac.get("gatilho") else []
    txt_gat, gat_ruim, gat_pend = "-", False, False
    if gats:
        partes = []
        for g in gats:
            icone = "✅" if g["batido"] else ("🔴" if frac > 0 and g["pct"] / frac < 100 else "🟢")
            gat_ruim = gat_ruim or icone == "🔴"
            gat_pend = gat_pend or not g["batido"]
            partes.append(f"{icone} {_fmt_pct_1(g['pct'])}")
        txt_gat = " · ".join(partes)
    if bm and bm["meta_tot"] > 0:
        cm = bm["com_meta"]
        pct = bm["real_tot"] / bm["meta_tot"] * 100
        proj = pct / frac if frac > 0 else None
        n_bat = int((cm["_pct"] >= 100).sum())
        if pac.get("_premia") == "total":
            if pct >= 100:
                sit = "✅ Total acima da meta"
            elif proj is not None and proj >= 100:
                sit = "🟢 No ritmo"
            elif proj is not None and proj >= 80:
                sit = "🟡 Abaixo do ritmo"
            else:
                sit = "🔴 Bem abaixo do ritmo"
            ordem = proj if proj is not None else pct
        else:
            # Premia por vendedor: quantos estão no ritmo de bater a própria meta
            no_ritmo = int(((cm["_pct"] >= 100) | ((cm["_pct"] / frac >= 100) if frac > 0 else False)).sum()) if len(cm) else 0
            share = no_ritmo / len(cm) * 100 if len(cm) else 0.0
            if len(cm) and n_bat == len(cm):
                sit = "✅ Todos bateram"
            elif share >= CORTE_VEND_NO_RITMO[0]:
                sit = f"🟢 {no_ritmo} de {len(cm)} no ritmo"
            elif share >= CORTE_VEND_NO_RITMO[1]:
                sit = f"🟡 {no_ritmo} de {len(cm)} no ritmo"
            else:
                sit = f"🔴 {no_ritmo} de {len(cm)} no ritmo"
            ordem = share
        if gat_ruim:
            sit = "🔴 Gatilho Distribuidora fora do ritmo"
        elif gat_pend and sit.startswith("✅"):
            sit = "🟢 Meta batida, gatilho pendente"
        base_nom = bm["base"][~bm["base"]["_vago"]]
        if bm["real_tot"] > 0 and len(base_nom) > 1:
            top = float(base_nom["_real"].max())
            if top / bm["real_tot"] * 100 > LIMITE_CONCENTRACAO:
                sit += f" · ⚠️ puxado por 1 vendedor ({_fmt_pct_1(top / bm['real_tot'] * 100)} do realizado)"
        return _completar_linha_panorama(pac, {"nome": pac["titulo"], "ind": bm["nome_ind"],
                       "total": f"{bm['fq'](bm['real_tot'])} / {bm['fq'](bm['meta_tot'])}",
                       "pct": _fmt_pct_1(pct), "proj": _fmt_pct_1(proj) if proj is not None else "-",
                       "bateram": f"{n_bat} de {len(cm)} ({_fmt_pct_1(n_bat / len(cm) * 100)})" if len(cm) else "-",
                       "gat": txt_gat, "sit": sit, "ordem": ordem})
    else:
        df_vp = pac["df_bruto_vendedores"]
        col_p = _col_premio_vendedor(pac["cols_num"])
        txt_prem = "-"
        if col_p and col_p in df_vp.columns:
            serie_p = extrair_serie_numerica(df_vp[col_p]).fillna(0.0)
            tipo_p = tipo_coluna(col_p, df_vp[col_p])
            valor_p = formatar_valor_unico(float(serie_p.sum()), "moeda" if tipo_p == "moeda" else "dec")
            if "CUPO" in normalizar_texto(col_p):
                valor_p += " cupons"
            txt_prem = f"Premiados: {int((serie_p > 0).sum())} · {valor_p}"
        if gats:
            # Sem meta individual, mas com Meta Distribuidora: a situação e os números vêm do gatilho
            g0 = gats[0]
            proj_g = g0["pct"] / frac if 0 < frac < 1 else None
            if all(g["batido"] for g in gats):
                sit_g = "✅ Meta Distribuidora batida"
            elif gat_ruim:
                sit_g = "🔴 Meta Distribuidora fora do ritmo"
            else:
                sit_g = "🟢 Meta Distribuidora no ritmo"
            return _completar_linha_panorama(pac, {"nome": pac["titulo"], "ind": "Meta Distribuidora",
                           "total": f"{g0['fq'](g0['real'])} / {g0['fq'](g0['meta'])}",
                           "pct": _fmt_pct_1(g0["pct"]), "proj": _fmt_pct_1(proj_g) if proj_g is not None else "-",
                           "bateram": txt_prem if txt_prem != "-" else "sem meta individual", "gat": txt_gat,
                           "sit": sit_g, "ordem": proj_g if proj_g is not None else g0["pct"]})
        return _completar_linha_panorama(pac, {"nome": pac["titulo"], "ind": "", "total": txt_prem, "pct": "-", "proj": "-",
                       "bateram": "-", "gat": txt_gat,
                       "sit": "🔴 Gatilho Distribuidora fora do ritmo" if gat_ruim else "Sem meta identificada",
                       "ordem": float("inf") if not gat_ruim else -1})


def _completar_linha_panorama(pac, linha):
    """Acrescenta 'Termina em' e as marcas ⚠️ (alerta de conferência) e ✎ (regra/configuração a conferir)."""
    linha = dict(linha)
    ref = pac.get("data_base")
    if ref:
        ini_v, fim_v = _periodo_ritmo(ref)
        _, _, du_rest, _ = _ritmo_info(ref)
        sit_v = situacao_vigencia(ref)
        linha["fim"] = ("encerrada" if sit_v == "encerrada" else
                        (f"começa {ini_v.strftime('%d/%m')}" if sit_v == "antes" else
                         f"{fim_v.strftime('%d/%m')} · {du_rest} d.u."))
    else:
        linha["fim"] = "—"
    marcas = []
    try:
        ign = _alertas_ignorados(pac["titulo"])
        if any(ign.get(a["chave"]) != a["valor"] for a in calcular_alertas_conferencia(pac)):
            marcas.append("⚠️")
    except Exception:
        pass
    if pac.get("_revisar") or (pac.get("regra") or {}).get("status") == "sugerida_ia":
        marcas.append("✎")
    linha["marcas"] = " ".join(marcas)
    return linha


# =====================================================================================
# FECHAMENTO PARA O FINANCEIRO — mesmo modelo dos arquivos "FECHAMENTO DE CAMPANHA - PG <mês> REF <mês>"
# (aba DISTRIBUIDORA com um bloco por campanha + Planilha2, ADMISSÃO e BASE EQUIPE vindas do Banco de Vendedores)
# =====================================================================================
from openpyxl.styles import Font as _XFont, PatternFill as _XFill, Border as _XBorder, Side as _XSide, Alignment as _XAlign
from openpyxl.styles.colors import Color as _XColor
from openpyxl.worksheet.pagebreak import Break as _XBreak

MESES_NOME_PT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro",
                 "Outubro", "Novembro", "Dezembro"]
FECH_EMPRESA = "DISTRIBUIDORA EXEMPLO LTDA"
FECH_ASSINATURA_PADRAO = "Responsável Financeiro"
FECH_DEPARTAMENTO = "DST"
FECH_PREMIO_MINIMO = 10.0  # opção "Só prêmios a partir de R$ 10,00" (marcada por padrão)
FECH_GERENCIAS_QUADRO = ["VENDAS ASSISTENCIA", "GER PORTO ALEGRE", "GER MANAUS", "GER CURITIBA", "GER SAO PAULO",
                         "GER RECIFE", "GER FORTALEZA", "GER FARMA BRASILIA", "GER DIGITAL", "MERCHANDISING",
                         "GER PET FLORIANOPOLIS", "GER PET SALVADOR", "GER PET BELO HORIZONTE"]  # mesma lista dos fechamentos de novembro
FECH_LINHAS_PAGINA = 60  # linhas por página A4 a 72% (margem de segurança: cabem ~67)
_FECH_NF_RS = '"R$"\\ #,##0.00;[Red]\\-"R$"\\ #,##0.00'
_FECH_NF_CONT = '_-"R$"\\ * #,##0.00_-;\\-"R$"\\ * #,##0.00_-;_-"R$"\\ * "-"??_-;_-@_-'
_FECH_FINO = _XSide(style="thin")


def _fech_borda(e=True, d=True, c=True, b=True):
    return _XBorder(left=_FECH_FINO if e else _XSide(), right=_FECH_FINO if d else _XSide(),
                    top=_FECH_FINO if c else _XSide(), bottom=_FECH_FINO if b else _XSide())


def _fech_fonte(nome="Arial", tam=8, neg=True, cor=None):
    if cor == "branco":
        return _XFont(name=nome, sz=tam, b=neg, color=_XColor(theme=0))
    if cor:
        return _XFont(name=nome, sz=tam, b=neg, color=cor)
    return _XFont(name=nome, sz=tam, b=neg)


def _fech_preench(cor):
    if cor == "cinza":
        return _XFill("solid", fgColor=_XColor(theme=0, tint=-0.1499984740745262))
    if cor == "preto":
        return _XFill("solid", fgColor=_XColor(theme=1, tint=0.0499893185216834))
    if cor == "branco":
        return _XFill("solid", fgColor=_XColor(theme=0))
    return _XFill("solid", fgColor=cor)


def _fech_cel(ws, ref, valor=None, fonte=None, preench=None, borda=None, alinh=None, nf=None):
    c = ws[ref]
    if valor is not None:
        c.value = valor
    if fonte is not None:
        c.font = fonte
    if preench is not None:
        c.fill = preench
    if borda is not None:
        c.border = borda
    if alinh:
        c.alignment = _XAlign(horizontal=alinh, vertical="center")
    if nf:
        c.number_format = nf
    return c


def titulo_fechamento_campanha(nome):
    """'Campanha Industria A - Dezembro' -> 'CAMPANHA INDUSTRIA A' (sem o mês, como nos fechamentos)."""
    t = re.sub(r"^\s*(campanha|acompanhamento)\s+", "", str(nome), flags=re.I)
    t = re.sub(r"\s*-\s*(" + "|".join(MESES_NOME_PT) + r")(\s+e\s+(" + "|".join(MESES_NOME_PT) + r"))?\s*$", "", t, flags=re.I)
    return "CAMPANHA " + t.strip(" -").upper()


def data_por_extenso(d):
    return f"Rio de Janeiro, {d.day:02d} de {MESES_NOME_PT[d.month - 1]} de {d.year}"


def premiados_fechamento(df, cols_num):
    """Quem recebe na campanha: linhas com prêmio > 0 na coluna de premiação em R$ da planilha.
    Devolve (DataFrame COD/NOME/EQUIPE/CATEGORIA/VALOR, nome da coluna) ou (None, motivo)."""
    col = next((c for c in (cols_num or []) if "PREMI" in normalizar_texto(c)), None)
    if not col or col not in df.columns:
        return None, "a planilha não tem coluna de prêmio em R$ (PRÊMIO / PREMIAÇÃO)"
    d = df.copy()
    d["_VALOR"] = extrair_serie_numerica(d[col]).fillna(0.0)
    d = d[d["_VALOR"] > 0.0049]
    if "VENDEDOR" in d.columns:
        d = d[~d["VENDEDOR"].fillna("").astype(str).str.strip().str.upper().str.startswith("TOTAL")]
    out = pd.DataFrame({
        "COD": d["COD"].fillna("").astype(str).str.strip().str.replace(r"\.0$", "", regex=True) if "COD" in d.columns else "",
        "NOME": d["VENDEDOR"].fillna("").astype(str).str.strip() if "VENDEDOR" in d.columns else "",
        "EQUIPE": d["EQUIPE"].fillna("").astype(str).str.strip() if "EQUIPE" in d.columns else "",
        "CATEGORIA": d["CATEGORIA"].fillna("").astype(str).str.strip() if "CATEGORIA" in d.columns else "",
        "VALOR": d["_VALOR"].round(4),
    })
    return out.reset_index(drop=True), col


def _fech_banco(df_banco):
    """Colunas do Banco de Vendedores usadas nas abas de apoio (nomes originais do arquivo)."""
    b = df_banco.copy() if df_banco is not None else pd.DataFrame()
    def col(*nomes):
        for n in nomes:
            if n in b.columns:
                return b[n].fillna("").astype(str).str.strip()
        return pd.Series([""] * len(b), index=b.index)
    dt = b["DtAdmis"] if "DtAdmis" in b.columns else pd.Series([None] * len(b), index=b.index)
    out = pd.DataFrame({
        "GERENCIA": col("GERENCIA_MASTER", "Gerencia"), "EQUIPE": col("EQUIPE_MASTER", "Equipe"),
        "VENDEDOR": col("VENDEDOR_MASTER", "Vend"), "COD": col("COD", "CodVend"),
        "CPF": col("CPF"), "DTADM": dt, "CATEG": col("CATEGORIA_MASTER", "Categ"),
    })
    return out[out["COD"] != ""].reset_index(drop=True)


def gerar_xlsx_fechamento(blocos, df_banco, periodo, assinatura, data_txt):
    """blocos: [{'titulo','referencia','premiados'(DataFrame)}]. Devolve os bytes do .xlsx."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DISTRIBUIDORA"
    for c, w in {"A": 2.33203125, "B": 18.0, "C": 43.6640625, "D": 24.0, "E": 19.88671875, "F": 13.33203125,
                 "G": 20.88671875, "H": 26.6640625, "I": 12.88671875, "J": 12.0}.items():
        ws.column_dimensions[c].width = w
    banco = _fech_banco(df_banco)
    gerencias = sorted(g for g in banco["GERENCIA"].unique() if g and not normalizar_texto(g).startswith("SEM GERENCIA"))
    f_cal = _fech_fonte("Calibri", 11, False)
    mapa_ger = dict(banco[banco["EQUIPE"] != ""].drop_duplicates("EQUIPE")[["EQUIPE", "GERENCIA"]].itertuples(index=False))
    s = 2
    for bl in blocos:
        pag_ini = 1 if s == 2 else s - 1  # cada bloco começa numa página nova
        dados = bl["premiados"]
        n = max(len(dados), 1)
        # Cabeçalho do bloco
        ws.merge_cells(f"B{s}:I{s}")
        _fech_cel(ws, f"B{s}", bl["titulo"], _fech_fonte("Calibri", 11, True), _fech_preench("cinza"), _fech_borda(), "center")
        for col in "CDEFGHI":
            _fech_cel(ws, f"{col}{s}", borda=_fech_borda(False, col == "I", True, True))
        ws.row_dimensions[s].height = 15
        ws.merge_cells(f"B{s + 1}:C{s + 1}")
        _fech_cel(ws, f"B{s + 1}", FECH_EMPRESA, _fech_fonte("Arial", 9), None, _fech_borda(True, False, True, False), "left")
        ws.merge_cells(f"B{s + 2}:C{s + 2}")
        _fech_cel(ws, f"B{s + 2}", "Relação de Cargos e Salários", _fech_fonte(), None, _fech_borda(True, False, False, False), "left")
        _fech_cel(ws, f"B{s + 3}", f"Período: {periodo}", _fech_fonte(), None, _fech_borda(True, False, False, False), "left")
        _fech_cel(ws, f"C{s + 3}", f"Referência - {bl['referencia']}", _fech_fonte(), alinh="left", nf="mmm-yy")
        lin_dep = s + 6
        _fech_cel(ws, f"I{s + 3}", fonte=_fech_fonte("Arial", 10), preench=_fech_preench("FFFFC000"),
                  borda=_fech_borda(False, True, False, False), nf=_FECH_NF_RS)
        _fech_cel(ws, f"J{s + 3}", f"=I{lin_dep}*4.65%+I{lin_dep}", _fech_fonte("Calibri", 11, True), nf=_FECH_NF_RS)
        for r in (s + 1, s + 2, s + 3):
            _fech_cel(ws, f"I{r}", borda=_fech_borda(False, True, False, False))
        ws.merge_cells(f"B{s + 4}:I{s + 4}")
        _fech_cel(ws, f"B{s + 4}", None, _fech_fonte("Arial", 8, True, "branco"), _fech_preench("preto"),
                  _fech_borda(True, True, False, False), "center")
        cab = ["Código ", "Nome do Funcionário", "Equipe", "Cargo", "Variável", "+ 2% Encargos Cartão ",
               "+ R$1,20 Taxa por Premiados", "Total"]
        for col, txt in zip("BCDEFGHI", cab):
            _fech_cel(ws, f"{col}{s + 5}", txt, _fech_fonte(), None,
                      _fech_borda(col == "B", col == "I", False, False), "center", _FECH_NF_CONT if col in "FGHI" else None)
        # Departamento + somas
        ini, fim = lin_dep + 1, lin_dep + n
        _fech_cel(ws, f"B{lin_dep}", "Departamento:", _fech_fonte(), None, _fech_borda(), "center")
        ws.merge_cells(f"C{lin_dep}:E{lin_dep}")
        _fech_cel(ws, f"C{lin_dep}", FECH_DEPARTAMENTO, _fech_fonte("Arial", 8, True, "FFFF0000"), _fech_preench("FFFFFF00"),
                  _fech_borda(), "center")
        for col in "DE":
            _fech_cel(ws, f"{col}{lin_dep}", borda=_fech_borda(False, col == "E", True, True))
        for col in "FGHI":
            _fech_cel(ws, f"{col}{lin_dep}", f"=SUM({col}{ini}:{col}{fim})",
                      _fech_fonte("Arial", 10 if col == "F" else 8), _fech_preench("FFFFFF00"), None, "center",
                      _FECH_NF_RS if col in "FH" else _FECH_NF_CONT)
        # Premiados
        for i in range(n):
            r = ini + i
            reg = dados.iloc[i] if i < len(dados) else None
            for col in "BCDE":
                _fech_cel(ws, f"{col}{r}", fonte=_fech_fonte(), preench=_fech_preench("branco"), borda=_fech_borda(), alinh="center")
            _fech_cel(ws, f"F{r}", fonte=_fech_fonte("Arial", 10), preench=_fech_preench("branco"), borda=_fech_borda(),
                      alinh="center", nf=_FECH_NF_RS)
            for col in "GHI":
                _fech_cel(ws, f"{col}{r}", fonte=_fech_fonte("Arial", 10), borda=_fech_borda(), alinh="center", nf=_FECH_NF_CONT)
            if reg is None:
                continue
            ws[f"B{r}"] = reg["COD"]
            ws[f"C{r}"] = reg["NOME"]
            ws[f"D{r}"] = f"=VLOOKUP(VALUE($B{r}),'BASE EQUIPE'!$A:$F,4,0)"
            ws[f"E{r}"] = f"=VLOOKUP(VALUE($B{r}),'BASE EQUIPE'!$A:$F,6,0)"
            ws[f"F{r}"] = float(reg["VALOR"])
            ws[f"G{r}"] = f"=F{r}*2%+F{r}"
            ws[f"H{r}"] = f"=IF(G{r}>0,1.2,0)"
            ws[f"I{r}"] = f'=IF(G{r}>0,G{r}+H{r},"-")'
            ws[f"J{r}"] = f"=VLOOKUP(D{r},Planilha2!A:B,2,FALSE)"
            ws[f"J{r}"].font = f_cal
        # Bloco grande: quebra manual a cada FECH_LINHAS_PAGINA linhas para a impressão ficar previsível
        while fim > pag_ini + FECH_LINHAS_PAGINA - 1:
            pag_ini += FECH_LINHAS_PAGINA
            ws.row_breaks.append(_XBreak(id=pag_ini - 1))
        # Quadro com todas as gerências do modelo (zeradas também) + qualquer outra que tenha premiado no bloco
        extras = sorted({mapa_ger.get(str(e).strip(), "") for e in dados["EQUIPE"]} - {""} - set(FECH_GERENCIAS_QUADRO)) if len(dados) else []
        ger_bloco = list(FECH_GERENCIAS_QUADRO) + extras
        # Data, assinatura e quadro nunca ficam divididos entre duas páginas
        r_data = fim + 5
        if r_data + 3 + len(ger_bloco) - 1 > pag_ini + FECH_LINHAS_PAGINA - 1:
            ws.row_breaks.append(_XBreak(id=fim + 1))
            pag_ini = fim + 2
        ws.merge_cells(f"C{r_data}:D{r_data}")
        _fech_cel(ws, f"C{r_data}", data_txt, f_cal, alinh="center")
        _fech_cel(ws, f"D{r_data + 1}", borda=_fech_borda(False, False, False, True))
        ws.merge_cells(f"C{r_data + 2}:D{r_data + 2}")
        _fech_cel(ws, f"C{r_data + 2}", assinatura, _fech_fonte(), None, _fech_borda(False, False, True, False), "center")
        _fech_cel(ws, f"D{r_data + 2}", borda=_fech_borda(False, False, True, False))
        r_q = r_data + 3
        for j, g in enumerate(ger_bloco):
            _fech_cel(ws, f"D{r_q + j}", g, f_cal, None, _fech_borda())
            _fech_cel(ws, f"E{r_q + j}", f"=SUMIFS($F${ini}:$F${fim},$J${ini}:$J${fim},$D{r_q + j})", f_cal, None,
                      _fech_borda(), "center", _FECH_NF_CONT)
        fim_bloco = r_q + max(len(ger_bloco), 1)
        ws.row_breaks.append(_XBreak(id=fim_bloco))
        s = fim_bloco + 2
    ws.print_area = f"A1:F{max(s - 1, 2)}"
    ws.page_setup.orientation = "portrait"
    # Como nos fechamentos originais: visualização de quebra de página (as linhas azuis), sem grade,
    # zoom 85%, A4 e as colunas de encargos/taxa/total (G:I) agrupadas fora da área de impressão
    ws.sheet_view.view = "pageBreakPreview"
    ws.sheet_view.zoomScale = 85
    ws.sheet_view.zoomScaleNormal = 85
    ws.sheet_view.zoomScaleSheetLayoutView = 85
    ws.sheet_view.showGridLines = False
    for col in "GHI":
        ws.column_dimensions[col].outline_level = 1
    ws.sheet_format.outlineLevelCol = 1
    ws.page_setup.paperSize = 9
    ws.page_setup.scale = 72
    ws.page_margins.left = ws.page_margins.right = 0.7086614173228347
    ws.page_margins.top = ws.page_margins.bottom = 0.7480314960629921

    # Planilha2: equipe -> gerência
    p2 = wb.create_sheet("Planilha2")
    p2["A1"], p2["B1"] = "DE", "PARA"
    mapa = banco[banco["EQUIPE"] != ""].drop_duplicates("EQUIPE")[["EQUIPE", "GERENCIA"]].sort_values(["GERENCIA", "EQUIPE"])
    for i, (eq, ger) in enumerate(mapa.itertuples(index=False), start=2):
        p2[f"A{i}"], p2[f"B{i}"] = eq, ger
    p2.column_dimensions["A"].width, p2.column_dimensions["B"].width = 24, 22

    # ADMISSÃO
    adm = wb.create_sheet("ADMISSÃO")
    for col, txt in zip("BCDEFG", ["Gerencia", "Equipe", "Vendedor", "Código Vendedor", "CPF", "Data Admissão"]):
        adm[f"{col}4"] = txt
        adm[f"{col}4"].font = _XFont(b=True)
    for i, reg in enumerate(banco.sort_values(["GERENCIA", "EQUIPE", "VENDEDOR"]).itertuples(index=False), start=5):
        adm[f"A{i}"] = f"=VALUE(F{i})"
        adm[f"B{i}"], adm[f"C{i}"], adm[f"D{i}"], adm[f"E{i}"], adm[f"F{i}"] = reg.GERENCIA, reg.EQUIPE, reg.VENDEDOR, reg.COD, reg.CPF
        dt = reg.DTADM
        if dt is not None and not (isinstance(dt, float) and pd.isna(dt)) and not pd.isna(dt):
            adm[f"G{i}"] = pd.Timestamp(dt).to_pydatetime()
            adm[f"G{i}"].number_format = "dd/mm/yyyy"
    for col, w in {"A": 13, "B": 18, "C": 20, "D": 42, "E": 15, "F": 14, "G": 14}.items():
        adm.column_dimensions[col].width = w

    # BASE EQUIPE
    be = wb.create_sheet("BASE EQUIPE")
    for col, txt in zip("BCDEFG", ["COD", "VENDEDOR", "EQUIPE", "GERENCIA", "CATEG", "Coluna1"]):
        be[f"{col}2"] = txt
        be[f"{col}2"].font = _XFont(b=True)
    for i, reg in enumerate(banco.itertuples(index=False), start=3):
        be[f"A{i}"] = f"=B{i}*1"
        be[f"B{i}"], be[f"C{i}"], be[f"D{i}"], be[f"E{i}"], be[f"F{i}"] = reg.COD, reg.VENDEDOR, reg.EQUIPE, reg.GERENCIA, reg.CATEG
        be[f"G{i}"] = f"=A{i}"
    for col, w in {"A": 9, "B": 9, "C": 42, "D": 22, "E": 20, "F": 18, "G": 9}.items():
        be.column_dimensions[col].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _mes_referencia_campanha(nome, mt, cfg):
    ref = date.fromtimestamp(mt)
    _, fim, _ = vigencia_campanha(nome, ref, cfg)
    return fim


@st.dialog("📥 Fechamento para o financeiro", width="large")
def dialogo_fechamento_financeiro(bases, df_banco):
    st.caption("Um arquivo com todas as campanhas marcadas, no mesmo modelo do fechamento enviado ao financeiro "
               "(aba DISTRIBUIDORA + Planilha2, ADMISSÃO e BASE EQUIPE). O valor sai da coluna de premiação de cada planilha.")
    so_acima = st.checkbox(f"Só prêmios a partir de {_fmt_rs(FECH_PREMIO_MINIMO)}", value=True, key="fech_min",
                           help=f"Ligado: quem tem menos de {_fmt_rs(FECH_PREMIO_MINIMO)} na campanha não entra no arquivo.")
    codigos_banco = set(_fech_banco(df_banco)["COD"])
    linhas, premiados, fora, sem_banco, dif_regra = [], {}, [], [], []
    n_abaixo, v_abaixo = 0, 0.0
    refs = []
    for nome, b in bases.items():
        df_p, col = premiados_fechamento(b["df"], b["cols_num"])
        if df_p is None:
            fora.append(f"{nome}: {col}")
            continue
        if so_acima:
            baixo = df_p["VALOR"] < FECH_PREMIO_MINIMO - 0.0049
            n_abaixo += int(baixo.sum())
            v_abaixo += float(df_p.loc[baixo, "VALOR"].sum())
            df_p = df_p[~baixo].reset_index(drop=True)
        fim = _mes_referencia_campanha(nome, b["mt"], b["cfg"])
        refs.append((fim.year, fim.month))
        premiados[nome] = df_p
        faltam = sorted(set(df_p.loc[~df_p["COD"].isin(codigos_banco), "NOME"]) | set(
            df_p.loc[df_p["COD"] == "", "NOME"]))
        if faltam:
            sem_banco.append(f"{nome}: " + ", ".join(faltam[:8]) + (f" e mais {len(faltam) - 8}" if len(faltam) > 8 else ""))
        try:
            pac = {"titulo": nome, "df_bruto_vendedores": filtrar_base_para_totais(b["df"], apenas_vendedores=True),
                   "df_completo": b["df"], "cols_num": b["cols_num"], "regras_mecanica": None,
                   "data_base": data_base_campanha(nome, date.fromtimestamp(b["mt"]), b["cfg"]),
                   "gatilho": ler_meta_distribuidora(b["arq"], b["mt"]), "regra": _normalizar_regra(b["cfg"].get("regra")),
                   "df_ranking": filtrar_base_para_totais(b["df"], apenas_vendedores=True), "_arq": b["arq"], "_mt": b["mt"]}
            if pac["regra"]["tipo"] != "planilha" and any("Na planilha" in str(l) for l in _linhas_regra_gestor(pac, pac["regra"], "TRADE", "fechamento")):
                dif_regra.append(nome)
        except Exception:
            pass
        linhas.append({"Incluir": len(df_p) > 0, "Campanha": nome, "Título no arquivo": titulo_fechamento_campanha(nome),
                       "Referência": MESES_NOME_PT[fim.month - 1], "Premiados": len(df_p),
                       "Variável (R$)": round(float(df_p["VALOR"].sum()), 2)})
    if not linhas:
        st.info("Nenhuma campanha tem coluna de premiação em R$.")
    else:
        ano, mes = max(set(refs), key=refs.count) if refs else (date.today().year, date.today().month)
        mes_pg = MESES_NOME_PT[mes % 12]
        tab = st.data_editor(
            pd.DataFrame(linhas), hide_index=True, use_container_width=True, key="fech_tabela",
            disabled=["Campanha", "Premiados", "Variável (R$)"],
            column_config={
                "Incluir": st.column_config.CheckboxColumn(width="small"),
                "Referência": st.column_config.SelectboxColumn(options=MESES_NOME_PT, required=True),
                "Variável (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
            },
        )
        c1, c2, c3 = st.columns([1, 1.3, 1.6])
        periodo = c1.selectbox("Período (pagamento):", MESES_NOME_PT, index=MESES_NOME_PT.index(mes_pg), key="fech_periodo")
        assinatura = c2.text_input("Assinatura:", value=FECH_ASSINATURA_PADRAO, key="fech_assinatura")
        data_txt = c3.text_input("Local e data:", value=data_por_extenso(date.today()), key="fech_data")
        if sem_banco or dif_regra or fora:
            with st.expander(f"⚠️ Conferência antes de enviar ({len(sem_banco)} sem cadastro · {len(dif_regra)} regra x planilha"
                             f" · {len(fora)} fora)", expanded=bool(sem_banco)):
                if sem_banco:
                    st.markdown("**Fora do Banco de Vendedores** (no Excel, Equipe e Cargo dariam #N/D):")
                    for t in sem_banco:
                        st.markdown(f"- {t}")
                if dif_regra:
                    st.markdown("**Regra configurada no portal diferente da planilha** (o arquivo usa a planilha): "
                                + ", ".join(dif_regra))
                if fora:
                    st.markdown("**Fora do arquivo:**")
                    for t in fora:
                        st.markdown(f"- {t}")
        escolhidas = tab[tab["Incluir"]]
        blocos = [{"titulo": str(r["Título no arquivo"]).strip() or titulo_fechamento_campanha(r["Campanha"]),
                   "referencia": r["Referência"], "premiados": premiados[r["Campanha"]]}
                  for _, r in escolhidas.iterrows()]
        tot = float(escolhidas["Variável (R$)"].sum()) if not escolhidas.empty else 0.0
        st.caption(f"{len(blocos)} campanha(s) · {int(escolhidas['Premiados'].sum()) if not escolhidas.empty else 0} "
                   f"premiado(s) · variável {_fmt_rs(tot)} (sem encargos e taxas)"
                   + (f" · {n_abaixo} prêmio(s) abaixo de {_fmt_rs(FECH_PREMIO_MINIMO)} fora ({_fmt_rs(v_abaixo)})" if n_abaixo else ""))
        if blocos:
            dados = gerar_xlsx_fechamento(blocos, df_banco, periodo, assinatura.strip() or FECH_ASSINATURA_PADRAO, data_txt)
            mes_ref = max(set(b["referencia"] for b in blocos), key=[b["referencia"] for b in blocos].count)
            st.download_button(
                "📥 Baixar fechamento (.xlsx)", data=dados, type="primary", use_container_width=True,
                file_name=f"FECHAMENTO DE CAMPANHA - PG {periodo.upper()} REF {mes_ref.upper()}{ano % 100}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


def renderizar_pagina_todas(arquivos, df_banco):
    st.subheader("📊 Todas as campanhas")
    gerencias_banco = _listar_gerencias_banco(df_banco)
    configs = obter_configs_campanhas(list(arquivos.keys()), gerencias_banco)

    # 1) Lê todas as campanhas já no recorte da configuração (gerências/equipes + zerados)
    bases, avisos = {}, []
    with st.spinner("Lendo as campanhas..."):
        for nome, cam in arquivos.items():
            if not cam or not os.path.exists(cam):
                continue
            mt = os.path.getmtime(cam)
            df_res, _, _, err = ler_campanha_dinamica(cam, mt)
            if err or df_res.empty:
                avisos.append(f"{nome}: {err or 'sem dados válidos'}")
                continue
            enr, anc = enriquecer_com_banco(df_res, df_banco, nome)
            registrar_foto_campanha(nome, enr, anc, date.fromtimestamp(mt))
            cfg = configs.get(nome, _config_padrao_vazia())
            df_c = _recorte_config_df(enr, cfg)
            cols_num = [c for c in df_c.columns if c not in anc and extrair_serie_numerica(df_c[c]).notna().any()]
            if df_c.empty:
                continue
            bases[nome] = {"df": df_c, "anc": anc, "mt": mt, "cols_num": cols_num, "cfg": cfg, "arq": cam}
    if not bases:
        st.info("Nenhuma campanha com dados dentro da configuração (⚙️).")
        return

    # 2) Barra lateral: visão + filtros (valem para todas as campanhas)
    st.sidebar.divider()
    st.sidebar.header("Ver como e filtros")
    if st.session_state.get("visao_insights") not in VISOES_INSIGHT_PAGINA:
        st.session_state["visao_insights"] = "AUTO"
    visao = st.sidebar.selectbox(
        "Ver como:", options=list(VISOES_INSIGHT_PAGINA.keys()),
        format_func=lambda v: VISOES_INSIGHT_PAGINA[v], key="visao_insights",
        help="Automático: o nível segue os filtros. Gerente/Supervisor/Vendedor: mostra o que essa pessoa recebe "
             "no e-mail (escolha a gerência, a equipe ou o vendedor abaixo).",
    )
    aviso_visao = st.sidebar.empty()
    st.sidebar.caption("Cada campanha já vem no recorte da sua configuração (⚙️).")
    filtros = {}
    uniao = pd.concat([b["df"] for b in bases.values()], ignore_index=True)
    for col in ["GERENCIA", "EQUIPE", "VENDEDOR"]:
        if col not in uniao.columns:
            continue
        opcoes = sorted(v for v in uniao[col].fillna("").astype(str).str.strip().unique() if v and v != "-")
        _limpar_selecao_multiselect(f"filtro_lateral_{col}", opcoes)
        esc = st.sidebar.multiselect(f"{col.capitalize()} ({len(opcoes)}):", options=opcoes, placeholder="Todos",
                                     key=f"filtro_lateral_{col}")
        filtros[col] = esc
        if esc:
            uniao = uniao[uniao[col].fillna("").astype(str).str.strip().isin(esc)]
    pend = _pendencia_visao(visao, filtros)
    if pend:
        aviso_visao.warning(pend)
    st.sidebar.write("")
    if st.sidebar.button("📥 Fechamento para o financeiro", use_container_width=True, key="btn_fechamento_fin",
                         help="Excel com os premiados de todas as campanhas, no modelo enviado ao financeiro."):
        dialogo_fechamento_financeiro(bases, df_banco)

    def _aplicar_filtros(df):
        for col, esc in filtros.items():
            if esc and col in df.columns:
                df = df[df[col].fillna("").astype(str).str.strip().isin(esc)]
        return df

    # 3) Pacotes por campanha (mesmo formato do e-mail)
    pacotes, cfg_ind_por_camp = [], {}
    for nome, b in bases.items():
        d = _aplicar_filtros(b["df"])
        if d.empty:
            continue
        pacotes.append({
            "titulo": nome, "df_bruto_vendedores": filtrar_base_para_totais(d, apenas_vendedores=True),
            "df_completo": d, "cols_num": b["cols_num"], "regras_mecanica": None,
            "data_base": data_base_campanha(nome, date.fromtimestamp(b["mt"]), b["cfg"]), "cor_fundo": identificar_cor_marca(nome),
            "premiar_gestores": b["cfg"].get("premiar_gestores", False), "_arq": b["arq"], "_mt": b["mt"],
            "gatilho": ler_meta_distribuidora(b["arq"], b["mt"]),
            "_premia": b["cfg"].get("premia_por", "vendedor"), "_unidade": b["cfg"].get("unidade", ""),
            "_revisar": bool(b["cfg"].get("revisar")),
            "regra": _normalizar_regra(b["cfg"].get("regra")),
            "df_ranking": filtrar_base_para_totais(b["df"], apenas_vendedores=True),
        })
        cfg_ind_por_camp[nome] = b["cfg"]["insight"]
    if not pacotes:
        st.info("Nenhuma campanha tem dados com os filtros escolhidos.")
        return

    # 4) Panorama: uma linha por campanha, clique leva para a página da campanha
    linhas = [_linha_panorama(pac, (cfg_ind_por_camp.get(pac["titulo"]) or {}).get("indicadores")) for pac in pacotes]
    linhas.sort(key=lambda l: l["ordem"])
    sit_por_camp = {l["nome"]: l["sit"] for l in linhas}
    ordem_camp = [l["nome"] for l in linhas]

    # Faixa de resumo: cada card é um filtro rápido (clicar de novo, ou em "Campanhas", limpa)
    def _grupo_sit(sit):
        if sit.startswith("✅"):
            return "bat"
        if sit.startswith("🟢"):
            return "rit"
        if sit[:1] in ("🟡", "🔴"):
            return "abx"
        return "sem"

    for l in linhas:
        l["grupo"] = _grupo_sit(l["sit"])
    cards = [
        ("todas", "Campanhas", len(linhas)),
        ("bat", "✅ Meta batida", sum(1 for l in linhas if l["grupo"] == "bat")),
        ("rit", "🟢 No ritmo", sum(1 for l in linhas if l["grupo"] == "rit")),
        ("abx", "🟡🔴 Abaixo do ritmo", sum(1 for l in linhas if l["grupo"] == "abx")),
        ("sem", "▫️ Sem meta identificada", sum(1 for l in linhas if l["grupo"] == "sem")),
    ]
    if st.session_state.get("todas_filtro_sit") not in {c[0] for c in cards if c[2] > 0} - {"todas"}:
        st.session_state["todas_filtro_sit"] = None
    filtro_sit = st.session_state.get("todas_filtro_sit")

    def _alternar_filtro_sit(grupo):
        atual = st.session_state.get("todas_filtro_sit")
        st.session_state["todas_filtro_sit"] = None if (grupo == "todas" or grupo == atual) else grupo

    st.markdown(
        "<style>.st-key-cards_resumo_todas button{min-height:78px;}"
        ".st-key-cards_resumo_todas button p{font-size:15px;line-height:1.35;}</style>",
        unsafe_allow_html=True,
    )
    try:
        caixa_cards = st.container(border=True, key="cards_resumo_todas")
    except TypeError:  # Streamlit antigo sem "key" em container: funciona igual, só sem o ajuste de altura
        caixa_cards = st.container(border=True)
    with caixa_cards:
        cols_k = st.columns(len(cards))
        for col_k, (grupo, rotulo, qtd) in zip(cols_k, cards):
            ativo = (filtro_sit == grupo) or (grupo == "todas" and not filtro_sit)
            col_k.button(
                f"**{qtd}**  \n{rotulo}", key=f"card_sit_{grupo}", use_container_width=True,
                type="primary" if ativo else "secondary", disabled=(qtd == 0 and grupo != "todas"),
                on_click=_alternar_filtro_sit, args=(grupo,),
                help="Mostra só estas campanhas no panorama e nos destaques. Clique de novo para ver todas.",
            )
        if filtro_sit:
            rot_f = next(r for g, r, _ in cards if g == filtro_sit)
            st.caption(f"Filtro rápido ativo: **{rot_f}**. Clique de novo no card (ou em Campanhas) para ver todas.")
        elif any(l["grupo"] == "sem" for l in linhas):
            st.caption("Sem meta identificada: campanha sem meta (ex.: por cupom) ou meta com nome de coluna não "
                       "reconhecido. Nesse caso, use o mapeamento manual de indicadores na ⚙️.")
    if pend:
        st.warning(pend)
    if filtro_sit:
        nomes_grupo = {l["nome"] for l in linhas if l["grupo"] == filtro_sit}
        linhas = [l for l in linhas if l["nome"] in nomes_grupo]
        pacotes = [p for p in pacotes if p["titulo"] in nomes_grupo]
        ordem_camp = [l["nome"] for l in linhas]

    def _render_panorama():
        with st.container(border=True):
            st.markdown("**Panorama** · da mais atrasada para a mais adiantada · clique no nome para abrir a campanha")
            larg = [2.5, 1.6, 0.8, 0.9, 1.2, 1.1, 1.0, 2.6]
            cab = st.columns(larg)
            for c, t in zip(cab, ["Campanha", "Realizado / Meta (total)", "% meta", "Projeção (total)",
                                  "Bateram (individual)", "Meta Distribuidora", "Termina em", "Situação"]):
                c.markdown(f"<span style='font-size:12px;color:#64748b;font-weight:600'>{t}</span>", unsafe_allow_html=True)
            for l in linhas:
                cols = st.columns(larg, vertical_alignment="center")
                rot = l["nome"] + (f" ({l['ind']})" if l["ind"] else "") + (f"  {l['marcas']}" if l.get("marcas") else "")
                cols[0].button(rot, key=f"ir_{_hash_texto(l['nome'])[:12]}", use_container_width=True,
                               on_click=_ir_para_campanha, args=(l["nome"],))
                for c, v in zip(cols[1:], [l["total"], l["pct"], l["proj"], l["bateram"], l["gat"], l.get("fim", "—"),
                                           l["sit"]]):
                    # "-" sozinho vira marcador de lista no markdown: usa travessão
                    c.markdown(html.escape("—" if str(v).strip() == "-" else str(v)))
            st.caption("Projeção = % atingido ÷ % do mês decorrido em dias úteis (indicador principal de cada campanha). "
                       "Bateram = vendedores que já atingiram a meta individual. Meta Distribuidora = aba \"Meta Distribuidora\" "
                       "da planilha (gatilho para liberar os prêmios), quando existir. Situação: campanha que premia "
                       "por vendedor conta quantos estão no ritmo de bater a própria meta (🟢 70%+ · 🟡 40-69% · "
                       "🔴 abaixo de 40%); campanha que premia pelo total usa o total e a projeção (⚙️ seção 4). "
                       "Termina em = fim da vigência e dias úteis restantes. ⚠️ = tem alerta de conferência na página "
                       "da campanha · ✎ = regra ou configuração ainda não conferida.")
        if avisos:
            with st.expander(f"{len(avisos)} arquivo(s) não lido(s)"):
                for a in avisos:
                    st.caption(a)

    _render_panorama()

    # 5) Destaques de todas as campanhas (+ IA sob demanda)
    if pend:
        return
    nome_visao = ""
    if visao in (None, "", "AUTO"):
        papel, rotulo = _nivel_visao_pagina(filtrar_base_para_totais(uniao, apenas_vendedores=True))
    else:
        papel = visao
        sel = filtros.get(REQUISITO_VISAO[visao][0]) if visao in REQUISITO_VISAO else None
        alvo = sel[0] if sel else ""
        if visao == "VENDEDOR":
            nome_visao = alvo
            rotulo = f"Visão Vendedor — {extrair_nome_pessoa_limpo(alvo)}"
        else:
            rotulo = "Visão Trade" if visao == "TRADE" else f"Visão {VISOES_INSIGHT_PAGINA[visao]} — {alvo}"
    if papel == "VENDEDOR":
        pacotes = [p for p in pacotes if not p["df_bruto_vendedores"].empty]

    cfg_ins = {"modo": MODOS_INSIGHT[0], "col_a": "", "col_b": "", "overrides_camp": cfg_ind_por_camp}
    if st.session_state.get("pag_modelo_todas") not in MODELOS_INSIGHT_EMAIL:
        st.session_state["pag_modelo_todas"] = "parcial"
    modelo = st.session_state["pag_modelo_todas"]
    insights = gerar_insights_destinatario(papel, nome_visao, pacotes, cfg_ins, modelo=modelo) if pacotes else []
    secoes = [i for i in insights if isinstance(i, dict) and i.get("itens")]
    prov, chave_api, _ = obter_credencial_ia_ativa()
    if st.session_state.get("pag_nivel_ia") not in NIVEIS_IA:
        st.session_state["pag_nivel_ia"] = "baixo"
    nivel = st.session_state["pag_nivel_ia"]
    chave_ia = f"ia_todas_{_hash_texto(papel, nome_visao, modelo, nivel, _insights_para_texto(insights))[:16]}"

    with st.container(border=True):
        st.markdown(f"**Destaques de todas as campanhas · {html.escape(rotulo)}**")
        st.caption(f"{len(pacotes)} campanha(s). Calculado só com vendedores, no recorte da configuração de cada campanha.")
        ia_ativa = IA_NOS_INSIGHTS and bool(prov and chave_api and secoes and papel != "VENDEDOR")
        if IA_NOS_INSIGHTS:
            c_mod, c_niv, c_btn = st.columns([2.2, 1.6, 1.3], vertical_alignment="bottom")
        else:
            c_mod, _c_vazio = st.columns([2.2, 2.9], vertical_alignment="bottom")
        with c_mod:
            st.selectbox("Momento da campanha:", options=list(MODELOS_INSIGHT_EMAIL.keys()),
                         format_func=lambda m: MODELOS_INSIGHT_EMAIL[m], key="pag_modelo_todas")
        clicou = False
        if IA_NOS_INSIGHTS:
          with c_niv:
            if ia_ativa:
                st.selectbox("Nível da IA:", options=list(NIVEIS_IA.keys()), format_func=lambda n: NIVEIS_IA[n],
                             key="pag_nivel_ia",
                             help="Com todas as campanhas, o gasto cresce com o número de campanhas. "
                                  "Médio/Alto: as prioridades cruzam campanhas.")
          with c_btn:
            if not ia_ativa:
                st.button("✨ Insight com IA", key="btn_ia_todas_off", use_container_width=True, disabled=True,
                          help="Vendedor não recebe IA." if papel == "VENDEDOR" else "IA indisponível ou sem destaques.")
            clicou = ia_ativa and st.button("✨ Insight com IA", key=f"btn_{chave_ia}", use_container_width=True,
                                            type="primary",
                                            help="Lê a mecânica de cada campanha (se ainda não leu) e redige com IA. Usa o cache.")
        if IA_NOS_INSIGHTS and papel == "VENDEDOR":
            st.caption("Vendedor recebe só a fórmula padrão, sem IA.")
        elif IA_NOS_INSIGHTS and not (prov and chave_api):
            st.caption("IA indisponível: chave GEMINI_API_KEY não encontrada.")
        if clicou:
            with st.spinner("Lendo as mecânicas e redigindo com IA..."):
                pac_ia = []
                for p in pacotes:
                    _, _, imgs = extrair_imagens_mecanica(p["_arq"], p["_mt"])
                    regras = obter_regras_mecanica(imgs, permitir_chamada=True) if imgs else None
                    pac_ia.append(dict(p, regras_mecanica=regras))
                base_ia = gerar_insights_destinatario(papel, nome_visao, pac_ia, cfg_ins, modelo=modelo)
                st.session_state["_ia_status_ultimo"] = None
                res = aprimorar_insights_com_ia_arquivo_gerado(papel, "", pac_ia, base_ia, cfg_ins, modelo=modelo,
                                                               nivel_ia=nivel)
                st.session_state[chave_ia] = (res, st.session_state.get("_ia_status_ultimo"))
        st.divider()

        if chave_ia in st.session_state:
            res, status = st.session_state[chave_ia]
            if status and status.get("origem") in ("nova", "cache"):
                st.markdown("**✨ Insight com IA**")
                for item in res:
                    if isinstance(item, dict) and item.get("itens"):
                        st.markdown(f"*{html.escape(str(item.get('titulo', '')))}*")
                        st.markdown(_html_itens_insight(item["itens"]), unsafe_allow_html=True)
                st.caption(f"IA: {status['detalhe']}")
                st.divider()
            elif status:
                st.warning(f"IA: {status['detalhe']}")

        if not secoes:
            st.caption("Sem destaques para este modelo nas campanhas e filtros escolhidos.")
        else:
            st.caption("Na mesma ordem do panorama. Campanhas abaixo do ritmo vêm abertas; as demais, recolhidas.")
        pos = {n: i for i, n in enumerate(ordem_camp)}
        for sec in sorted(secoes, key=lambda x: pos.get(x.get("titulo"), len(pos))):
            titulo = str(sec.get("titulo", ""))
            sit = sit_por_camp.get(titulo, "")
            aberta = bool(filtro_sit) or not (sit.startswith("✅") or sit.startswith("🟢"))
            emoji = sit[:1] if sit[:1] in ("✅", "🟢", "🟡", "🔴") else "▫️"
            with st.expander(f"{emoji} {titulo}", expanded=aberta):
                c_s, c_a = st.columns([5, 1.2], vertical_alignment="center")
                with c_s:
                    if sit:
                        st.caption(sit)
                with c_a:
                    if titulo in arquivos:
                        st.button("Abrir →", key=f"abrir_{_hash_texto(titulo)[:12]}", use_container_width=True,
                                  on_click=_ir_para_campanha, args=(titulo,))
                st.markdown(_html_itens_insight(sec["itens"]), unsafe_allow_html=True)

    fer_mes = feriados_considerados_no_mes(date.today())
    st.caption("📅 Ritmo em dias úteis. "
               + (f"Feriados/dias sem expediente neste mês: {_resumir_datas(fer_mes)}." if fer_mes else ""))


# ==============================================================================
# FRONT-END STREAMLIT
# ==============================================================================
arquivos = listar_arquivos(CAMINHO_PASTA)
if not st.session_state.get("_cache_leitura_limpo"):
    limpar_cache_leitura(so_antigos=True)
    st.session_state["_cache_leitura_limpo"] = True
mtime_banco = os.path.getmtime(CAMINHO_BANCO) if os.path.exists(CAMINHO_BANCO) else 0
df_banco = carregar_banco_vendedores(CAMINHO_BANCO, mtime_banco)
aprender_prefixos_nome_banco(df_banco)

if not arquivos:
    st.warning(f"Nenhum arquivo Excel encontrado na pasta: {CAMINHO_PASTA}")
    st.stop()

if st.session_state.get("tela_config"):
    if st.sidebar.button("← Voltar ao painel", type="primary", use_container_width=True, key="cfg_voltar_sidebar"):
        st.session_state["tela_config"] = False
        st.rerun()
    renderizar_tela_configuracao(arquivos, df_banco)
    st.stop()

if st.sidebar.button("⚙️ Configurar campanhas", use_container_width=True,
                     help="Quem recebe cada campanha, equipes, visão de insight, zerados e mecânica."):
    st.session_state["tela_config"] = True
    st.rerun()

st.title("Painel Dinâmico de Campanhas")

st.sidebar.header("Campanha & Dados")
opcoes_campanha = [OPCAO_TODAS_CAMPANHAS] + list(arquivos.keys())
# A escolha fica guardada em "camp_atual" (chave comum, não de widget): quando a tela da ⚙️ é aberta,
# o Streamlit descarta o estado da caixa de seleção; ao voltar, ela é restaurada daqui.
if "camp_ir_para" in st.session_state:
    st.session_state["camp_atual"] = st.session_state.pop("camp_ir_para")
if st.session_state.get("camp_atual") not in opcoes_campanha:
    st.session_state["camp_atual"] = OPCAO_TODAS_CAMPANHAS  # painel inicial: visão geral
st.session_state["camp_sel"] = st.session_state["camp_atual"]


def _guardar_campanha_escolhida():
    st.session_state["camp_atual"] = st.session_state.get("camp_sel")


nome_selecionado = st.sidebar.selectbox(
    "Selecione a Campanha:", opcoes_campanha, key="camp_sel", on_change=_guardar_campanha_escolhida,
    format_func=lambda n: "📊 Todas as campanhas" if n == OPCAO_TODAS_CAMPANHAS else n,
)
msg_atualizacao = st.session_state.pop("atualizacao_msg", None)
if msg_atualizacao:
    st.success(msg_atualizacao)
exp_atualizar = st.sidebar.expander("🔄 Atualizar planilhas", expanded=False)
exp_atualizar.caption("Relê os arquivos do Excel (use quando uma planilha da pasta foi alterada). "
                      "Não muda o que está sendo exibido.")
if nome_selecionado == OPCAO_TODAS_CAMPANHAS:
    if exp_atualizar.button("Todas as planilhas", use_container_width=True, key="btn_atualizar_todas",
                            help="Relê do zero todas as planilhas da pasta e o Banco de Vendedores."):
        atualizar_todas_campanhas(arquivos)
    renderizar_pagina_todas(arquivos, df_banco)
    st.stop()
caminho = arquivos[nome_selecionado]
mtime = os.path.getmtime(caminho)

if exp_atualizar.button("Só esta planilha", use_container_width=True, key="btn_atualizar_esta",
                        help="Relê só a planilha desta campanha."):
    limpar_cache_leitura(caminho); os.utime(caminho, None)
    st.session_state["atualizacao_msg"] = f"Planilha atualizada: {nome_selecionado}."
    st.rerun()
if exp_atualizar.button("Todas as planilhas", use_container_width=True, key="btn_atualizar_todas",
                        help="Relê do zero todas as planilhas da pasta e o Banco de Vendedores."):
    atualizar_todas_campanhas(arquivos)

df_resultados, ancoras, aba, erro = ler_campanha_dinamica(caminho, mtime)

if erro: st.error(erro); st.stop()
if df_resultados.empty: st.warning(f"Tabela lida com sucesso na aba '{aba}', mas sem dados válidos."); st.stop()

# ==============================================================================
# BLOCO DE MECÂNICA DA CAMPANHA (CONTEXTO ANTES DOS DADOS)
# ==============================================================================
cor_sugerida = identificar_cor_marca(nome_selecionado)
cor_texto_calculada = calcular_contraste_texto(cor_sugerida)

tem_aba_mecanica, nome_aba_mec, imagens_mecanica = extrair_imagens_mecanica(caminho, mtime)

# Cabeçalho: nome, etiquetas (preenchidas depois dos cálculos) e ações
area_cabecalho = st.container(border=True)
with area_cabecalho:
    col_titulo, col_btn_email, col_btn_pdf = st.columns([3.4, 1.4, 1.5], vertical_alignment="center")
    with col_titulo:
        st.markdown(f"<h2 style='margin:0;padding:0'>{html.escape(nome_selecionado)}</h2>", unsafe_allow_html=True)
    with col_btn_email:
        clicou_abrir_email = st.button(
            "📧 Disparar E-mails",
            use_container_width=True,
            help="Envia atualizações personalizadas por cargo (Gerente, Supervisor ou Vendedor) com insights automáticos.",
        )
    with col_btn_pdf:
        clicou_abrir_pdf = st.button(
            "📤 Exportar PDF / PPT",
            use_container_width=True,
            help="Gera arquivos consolidados em PDF ou PowerPoint agrupando campanhas por Gerência.",
        )
    area_etiquetas = st.empty()

with st.expander("🖼️ Mecânica, regulamento e leitura da IA", expanded=False):
    if tem_aba_mecanica and imagens_mecanica:
        col_esq, col_centro, col_dir = st.columns([1, 4, 1])
        with col_centro:
            for idx, img_bytes in enumerate(imagens_mecanica):
                st.image(img_bytes, use_container_width=True)
                if len(imagens_mecanica) > 1:
                    st.caption(f"Imagem {idx + 1} de {len(imagens_mecanica)} (Aba: {nome_aba_mec})")

            st.download_button(
                label="⬇️ Baixar Imagem da Mecânica",
                data=imagens_mecanica[0],
                file_name=f"Mecanica_{nome_selecionado}.png",
                mime="image/png",
                use_container_width=True,
            )
            renderizar_regras_mecanica_ia(imagens_mecanica, chave=f"mec_ia_{normalizar_texto(nome_selecionado)}")
    elif tem_aba_mecanica and not imagens_mecanica:
        st.warning(
            f"A aba **'{nome_aba_mec}'** foi encontrada neste arquivo, mas **nenhuma imagem** está inserida nela.\n\n"
            "**Como fazer a imagem aparecer aqui:**\n"
            "1. Abra o arquivo Excel da campanha e vá até a aba **`Mecânica`**.\n"
            "2. No menu superior do Excel, clique em **Inserir → Ilustrações → Imagens** (ou cole o print da campanha com `Ctrl + V` dentro da aba).\n"
            "3. Salve o arquivo Excel (`Ctrl + S`) e clique no botão **Atual** na barra lateral esquerda."
        )
    else:
        st.info(
            "**Aba 'Mecânica' não encontrada neste arquivo Excel.**\n\n"
            "**Para exibir a imagem explicativa da campanha aqui:**\n"
            "1. Abra a planilha desta campanha no Excel.\n"
            "2. Crie uma nova aba chamada exatamente **`Mecânica`** (pode ser com ou sem acento).\n"
            "3. Cole ou insira a imagem do regulamento/mecânica dentro dessa aba.\n"
            "4. Salve o arquivo (`Ctrl + S`) e clique em **Atual** no menu lateral."
        )

# Insights e alertas aparecem logo abaixo da mecânica (preenchidos depois dos filtros)
area_insights_pagina = st.container()

# ==============================================================================
# CRUZAMENTO COM BANCO DE VENDEDORES
# ==============================================================================
df_enriquecido, ancoras = enriquecer_com_banco(df_resultados, df_banco, nome_selecionado)
registrar_foto_campanha(nome_selecionado, df_enriquecido, ancoras, date.fromtimestamp(mtime))
limpar_historico_antigo(list(arquivos.keys()))

# ==============================================================================
# 1. FILTROS DE HIERARQUIA NA BARRA LATERAL (COM DICAS ADAPTATIVAS EM CASCATA)
# ==============================================================================
st.sidebar.divider()
st.sidebar.header("Ver como e filtros")
df_base_filtro = df_enriquecido.copy()
cfg_pagina = obter_configs_campanhas([nome_selecionado], _listar_gerencias_banco(df_banco)).get(
    nome_selecionado, _config_padrao_vazia())
hash_camp_pag = _hash_texto(nome_selecionado)[:10]
mostrar_fora_cfg = False
if cfg_pagina["gerencias"]:
    mostrar_fora_cfg = st.sidebar.checkbox(
        "Mostrar fora da configuração", value=False, key=f"fora_cfg_{hash_camp_pag}",
        help="Desmarcado: a página mostra só as gerências/equipes configuradas na ⚙️ (filtros, tabela e TOTAL). "
             "Marque para conferir quem ficou de fora.",
    )
    if not mostrar_fora_cfg:
        df_base_filtro = _recorte_config_df(df_base_filtro, cfg_pagina)
        st.sidebar.caption("Mostrando só as gerências/equipes da configuração (⚙️).")

# "Ocultar valores zerados" fica na tela principal, mas precisa valer ANTES dos filtros da barra lateral
# (senão o filtro de vendedor lista quem já foi escondido). Lê o estado do widget pela chave.
chave_oz_pag = (f"oz_pag_{hash_camp_pag}_{int(bool(cfg_pagina['ocultar_zerados']))}_"
                f"{_hash_texto(cfg_pagina['col_zerados'])[:6]}")
chave_ozc_pag = f"ozc_pag_{hash_camp_pag}_{_hash_texto(cfg_pagina['col_zerados'])[:6]}"
cols_num_pre = [c for c in df_base_filtro.columns if c not in ancoras
                and extrair_serie_numerica(df_base_filtro[c]).notna().any()]
df_cfg_sem_zero = df_base_filtro.copy()  # base dos insights: zerados escondem linha da tabela, não entram no cálculo
if st.session_state.get(chave_oz_pag, bool(cfg_pagina["ocultar_zerados"])) and cols_num_pre:
    col_z_pre = st.session_state.get(chave_ozc_pag, cfg_pagina["col_zerados"])
    df_base_filtro = df_base_filtro[_mascara_nao_zerado(df_base_filtro, col_z_pre, cols_num_pre)]

colunas_para_filtrar = [c for c in ["GERENCIA", "EQUIPE", "VENDEDOR"] if c in df_base_filtro.columns]
filtros_ativos_tela = {}
gerencias_filtradas_tela = []

if st.session_state.get("visao_insights") not in VISOES_INSIGHT_PAGINA:
    st.session_state["visao_insights"] = "AUTO"
visao_insights = st.sidebar.selectbox(
    "Ver como:",
    options=list(VISOES_INSIGHT_PAGINA.keys()),
    format_func=lambda v: VISOES_INSIGHT_PAGINA[v],
    key="visao_insights",
    help="Automático: o nível segue os filtros. Gerente/Supervisor/Vendedor: mostra o que essa pessoa recebe "
         "no e-mail (escolha a gerência, a equipe ou o vendedor abaixo).",
)
aviso_visao_lateral = st.sidebar.empty()

if "GERENCIA" in df_base_filtro.columns and not cfg_pagina["gerencias"]:
    gers_na_base = sorted([v for v in df_base_filtro["GERENCIA"].fillna("").astype(str).str.strip().unique() if v and v != "-"])
    ind_lat, gers_sug_lat = sugerir_gerencias_por_campanha(nome_selecionado, gers_na_base)
    if ind_lat and gers_sug_lat:
        st.sidebar.caption(f"Elegíveis ({ind_lat}): {', '.join(gers_sug_lat)}")

for col in colunas_para_filtrar:
    valores_unicos = sorted([v for v in df_base_filtro[col].fillna("").astype(str).str.strip().unique() if v and v != "-"])
    _limpar_selecao_multiselect(f"filtro_lateral_{col}", valores_unicos)
    escolhas = st.sidebar.multiselect(
        f"{col.capitalize()} ({len(valores_unicos)}):",
        options=valores_unicos,
        placeholder="Todos",
        key=f"filtro_lateral_{col}",
    )
    if col == "GERENCIA":
        gerencias_filtradas_tela = escolhas
    filtros_ativos_tela[col] = escolhas
    if escolhas:
        df_base_filtro = df_base_filtro[df_base_filtro[col].fillna("").astype(str).str.strip().isin(escolhas)]

# Insights: mesmos filtros de gerência/equipe/vendedor, mas SEM o filtro de zerados e de categoria
df_para_insights = df_cfg_sem_zero
for _col_f, _esc_f in filtros_ativos_tela.items():
    if _esc_f and _col_f in df_para_insights.columns:
        df_para_insights = df_para_insights[df_para_insights[_col_f].fillna("").astype(str).str.strip().isin(_esc_f)]
if "CATEGORIA" in df_base_filtro.columns:
    with st.sidebar.expander("Mais filtros", expanded=bool(st.session_state.get("filtro_lateral_CATEGORIA"))):
        valores_cat = sorted([v for v in df_base_filtro["CATEGORIA"].fillna("").astype(str).str.strip().unique() if v and v != "-"])
        _limpar_selecao_multiselect("filtro_lateral_CATEGORIA", valores_cat)
        escolhas_cat = st.multiselect(
            f"Categoria ({len(valores_cat)}):", options=valores_cat, placeholder="Todos",
            key="filtro_lateral_CATEGORIA", help="Filtra só a tabela. Não muda a visão dos insights.",
        )
    if escolhas_cat:
        df_base_filtro = df_base_filtro[df_base_filtro["CATEGORIA"].fillna("").astype(str).str.strip().isin(escolhas_cat)]

pendencia_visao_lateral = _pendencia_visao(visao_insights, filtros_ativos_tela)
if pendencia_visao_lateral:
    aviso_visao_lateral.warning(pendencia_visao_lateral)

# ==============================================================================
# 2. BARRA DE CONTROLE CONTEXTUAL + RENDERIZAÇÃO DA TABELA PRINCIPAL
# ==============================================================================
df_tela = df_base_filtro.copy()
colunas_dinamicas = [c for c in df_tela.columns if c not in ancoras]
colunas_numericas = [c for c in colunas_dinamicas if extrair_serie_numerica(df_tela[c]).notna().any()]

ordem_colunas = [c for c in ancoras if c in df_tela.columns] + colunas_dinamicas
ordem_colunas = list(dict.fromkeys(ordem_colunas))

def _alternar_todas(prefixo, colunas):
    novo_valor = st.session_state[f"{prefixo}_todas"]
    for c in colunas:
        st.session_state[f"{prefixo}_{c}"] = novo_valor

prefixo_cols = f"vis_{nome_selecionado}"

st.subheader("Resultados")

if clicou_abrir_email:
    # Ao abrir o disparo, traz o modelo de insight escolhido na página desta campanha
    modelo_da_pagina = st.session_state.get(f"pag_modelo_{_hash_texto(nome_selecionado)[:10]}")
    if modelo_da_pagina in MODELOS_INSIGHT_EMAIL:
        st.session_state["mail_modelo_insight"] = modelo_da_pagina
if clicou_abrir_email or st.session_state.pop("reabrir_modal_email", False):
    abrir_modal_disparo_emails(
        campanha_atual=nome_selecionado,
        todos_arquivos=arquivos,
        df_banco=df_banco,
        gerencias_tela_atual=gerencias_filtradas_tela,
    )
elif clicou_abrir_pdf or st.session_state.pop("reabrir_modal_pdf", False):
    abrir_modal_exportacao_pdf(
        campanha_atual=nome_selecionado,
        todos_arquivos=arquivos,
        df_banco=df_banco,
        gerencias_tela_atual=gerencias_filtradas_tela,
    )

col_zero_chk, col_zero_sel, col_gestao_chk, col_ocultar_gest, col_pop = st.columns(
    [1.8, 2.0, 2.2, 1.8, 1.1], vertical_alignment="center"
)

with col_zero_chk:
    esconder_zerados = st.checkbox("Ocultar valores zerados", value=bool(cfg_pagina["ocultar_zerados"]),
                                   key=chave_oz_pag,
                                   help="Vem como está na configuração da campanha (⚙️). Pode mudar só para esta tela.")

with col_zero_sel:
    if esconder_zerados and colunas_numericas:
        opcoes_zero_pag = [OPCAO_ULTIMA_COL_ZERADOS] + colunas_numericas
        if st.session_state.get(chave_ozc_pag) not in opcoes_zero_pag:
            st.session_state.pop(chave_ozc_pag, None)
        idx_z = opcoes_zero_pag.index(cfg_pagina["col_zerados"]) if cfg_pagina["col_zerados"] in opcoes_zero_pag else 0
        col_ref = st.selectbox(
            "Coluna de referência (zero):",
            options=opcoes_zero_pag,
            index=idx_z,
            label_visibility="collapsed",
            key=chave_ozc_pag,
            help="Padrão: esconde só quem está sem nenhum valor. Escolhendo uma coluna, esconde quem está zerado nela. "
                 "Só esconde linhas da tabela: os destaques usam todos os vendedores.",
        )
        df_tela = df_tela[_mascara_nao_zerado(df_tela, col_ref, colunas_numericas)]

# Insights da página: mesmos filtros da barra lateral + "Ocultar valores zerados" da tela
with area_insights_pagina:
    df_para_insights.attrs = dict(df_enriquecido.attrs)
    renderizar_insights_pagina(
        nome_selecionado,
        df_para_insights.copy(),
        ancoras,
        imagens_mecanica if tem_aba_mecanica else [],
        mtime,
        cor_sugerida,
        df_banco,
        filtros_ativos=filtros_ativos_tela,
        visao=visao_insights,
        gatilho=ler_meta_distribuidora(caminho, mtime),
        df_ranking=_base_ranking_campanha(nome_selecionado, df_enriquecido),
    )
area_etiquetas.markdown(_html_etiquetas_pagina(nome_selecionado, mtime), unsafe_allow_html=True)

with col_gestao_chk:
    apenas_vendedores_no_total = st.checkbox(
        "Somar só Vendedores no TOTAL",
        value=True,
        help="Ignora Gerentes, Supervisores e Internos no cálculo da linha TOTAL para não duplicar valores.",
    )

with col_ocultar_gest:
    ocultar_linhas_gestao = st.checkbox(
        "Ocultar Gerentes/Sup.",
        value=False,
        help="Remove as linhas de Gerentes e Supervisores da visualização da tabela.",
    )
    if ocultar_linhas_gestao:
        df_tela = df_tela[mascara_apenas_vendedores(df_tela)]

with col_pop:
    with st.popover("👁️ Colunas", use_container_width=True):
        st.checkbox(
            "Selecionar todas", value=True, key=f"{prefixo_cols}_todas",
            on_change=_alternar_todas, args=(prefixo_cols, ordem_colunas),
        )
        st.divider()
        for c in ordem_colunas:
            st.checkbox(c, value=True, key=f"{prefixo_cols}_{c}")

qtd_gestores_na_tela = int((~mascara_apenas_vendedores(df_tela)).sum())
aviso_gestores = (
    f" · **{qtd_gestores_na_tela} Gerente(s)/Sup.** desconsiderado(s) do TOTAL"
    if (apenas_vendedores_no_total and qtd_gestores_na_tela > 0)
    else ""
)
st.caption(
    f"Aba lida: {aba} · **{len(df_tela)} registro(s)** exibido(s){aviso_gestores} — Clique no cabeçalho para ordenar ou arraste as colunas."
)

df_exibicao = df_tela[ordem_colunas].copy()

if df_exibicao.empty:
    st.info("Nenhum registro encontrado com os filtros atuais.")
    st.stop()

colunas_visiveis = [c for c in ordem_colunas if st.session_state.get(f"{prefixo_cols}_{c}", True)]
if not colunas_visiveis:
    st.info("Nenhuma coluna selecionada. Marque ao menos uma em Colunas.")
    st.stop()

colunas_numericas_visiveis = [c for c in colunas_numericas if c in colunas_visiveis]

linha_total = calcular_linha_totais(
    df_tela,
    "TOTAL",
    colunas_numericas_visiveis,
    colunas_visiveis,
    apenas_vendedores=apenas_vendedores_no_total,
)

grid_response = renderizar_grid_com_total_fixo(
    df_exibicao[colunas_visiveis], linha_total, colunas_numericas_visiveis, df_enriquecido,
    cor_sugerida, cor_texto_calculada, chave=f"grid_{nome_selecionado}",
)

# ==============================================================================
# SINCRONIZAÇÃO 1:1 DO ESTADO VISUAL DO GRID PARA O E-MAIL / IMAGEM
# ==============================================================================
df_sincronizado = df_exibicao[colunas_visiveis].copy()

if grid_response is not None:
    if hasattr(grid_response, "data") and grid_response.data is not None:
        df_retornado = pd.DataFrame(grid_response.data)
        cols_validas = [c for c in colunas_visiveis if c in df_retornado.columns]
        if cols_validas:
            df_sincronizado = df_retornado[cols_validas].copy()

    if hasattr(grid_response, "columns_state") and grid_response.columns_state:
        cols_grid_ordenadas = [
            col_state["colId"]
            for col_state in grid_response.columns_state
            if not col_state.get("hide", False) and col_state.get("colId") in df_sincronizado.columns
        ]
        if cols_grid_ordenadas:
            df_sincronizado = df_sincronizado[cols_grid_ordenadas]

colunas_finais_html = list(df_sincronizado.columns)
colunas_num_finais_html = [c for c in colunas_numericas if c in colunas_finais_html]

# ==============================================================================
# 3. CARD E-MAIL & WHATSAPP (ESPELHO EXATO DA TABELA ACIMA)
# ==============================================================================
st.divider()
st.header("Card Formatado para E-mail / WhatsApp")

area_botao = st.container()
area_inputs = st.container()
area_preview = st.container()

with area_inputs:
    col_a, col_b = st.columns([1, 3])
    with col_a:
        cor_marca = st.color_picker("Cor principal da marca", cor_sugerida)
        cor_texto_final = calcular_contraste_texto(cor_marca)
    with col_b:
        regras = st.text_area("Regras da campanha (opcional)", placeholder="Ex.: Bateu a meta, levou o prêmio!")

df_dados_html = df_sincronizado.copy()

if not df_sincronizado.empty and colunas_finais_html:
    df_calc_email = df_sincronizado.copy()
    if apenas_vendedores_no_total and "COD" in df_calc_email.columns and "COD" in df_tela.columns:
        cods_vendedores = set(df_tela[mascara_apenas_vendedores(df_tela)]["COD"].astype(str))
        df_calc_email = df_calc_email[df_calc_email["COD"].astype(str).isin(cods_vendedores)]
    elif apenas_vendedores_no_total:
        df_calc_email = filtrar_base_para_totais(df_calc_email, apenas_vendedores=True)

    linha_total_email = calcular_linha_totais(
        df_calc_email,
        "TOTAL",
        colunas_num_finais_html,
        colunas_finais_html,
        apenas_vendedores=False,
    )
    df_dados_html = pd.concat([df_dados_html, pd.DataFrame([linha_total_email])], ignore_index=True)

df_html_formatado = formatar_valores_df(df_dados_html, colunas_num_finais_html, df_enriquecido)
card = gerar_card(nome_selecionado, df_html_formatado, cor_marca, cor_texto_final, regras)

botoes_copiar_js = f"""
<html lang="pt-BR">
<head>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
  body {{
    margin: 0;
    padding: 0;
    display: flex;
    align-items: center;
    gap: 12px;
    height: 100vh;
    font-family: sans-serif;
  }}
  .botao-acao {{
    padding: 10px 18px;
    border-radius: 6px;
    cursor: pointer;
    font-size: 14px;
    font-weight: bold;
    box-shadow: 0 2px 5px rgba(0,0,0,0.12);
    transition: transform 0.1s ease, opacity 0.2s ease;
    display: inline-flex;
    align-items: center;
    gap: 6px;
  }}
  .botao-acao:active {{ transform: scale(0.97); }}
  .btn-html {{
    background-color: {cor_marca};
    color: {cor_texto_final};
    border: 2px solid {cor_marca};
  }}
  .btn-img {{
    background-color: #ffffff;
    color: #1e293b;
    border: 2px solid #cbd5e1;
  }}
  .btn-img:hover {{
    background-color: #f8fafc;
    border-color: #94a3b8;
  }}
</style>
</head>
<body>
  <button id="btn-html" class="botao-acao btn-html">📋 Copiar Tabela (E-mail / Editável)</button>
  <button id="btn-img" class="botao-acao btn-img">🖼️ Copiar como Imagem (WhatsApp)</button>

  <div id="html-oculto" style="position: fixed; left: -9999px; top: 0; width: 1050px; background: #ffffff; padding: 8px;">
    {card}
  </div>

  <script>
    document.getElementById('btn-html').addEventListener('click', function() {{
      var div = document.getElementById('html-oculto');
      var range = document.createRange();
      range.selectNodeContents(div);
      var sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);

      try {{
        document.execCommand('copy');
        var btn = document.getElementById('btn-html');
        var textoAntigo = btn.innerText;
        btn.innerText = 'Tabela Copiada! (Cole no Outlook)';
        btn.style.backgroundColor = '#008C46';
        btn.style.borderColor = '#008C46';
        btn.style.color = '#ffffff';
        setTimeout(function() {{
          btn.innerText = textoAntigo;
          btn.style.backgroundColor = '{cor_marca}';
          btn.style.borderColor = '{cor_marca}';
          btn.style.color = '{cor_texto_final}';
        }}, 3000);
      }} catch(e) {{
        console.error(e);
      }}
      sel.removeAllRanges();
    }});

    document.getElementById('btn-img').addEventListener('click', async function() {{
      var btn = document.getElementById('btn-img');
      var textoAntigo = btn.innerText;
      btn.innerText = 'Gerando imagem...';
      btn.disabled = true;

      try {{
        var elemento = document.querySelector('#html-oculto > div');
        var canvas = await html2canvas(elemento, {{
          scale: 2,
          backgroundColor: '#ffffff',
          useCORS: true
        }});

        canvas.toBlob(async function(blob) {{
          try {{
            await navigator.clipboard.write([
              new ClipboardItem({{ 'image/png': blob }})
            ]);
            btn.innerText = 'Imagem Copiada! (Cole no WhatsApp)';
            btn.style.backgroundColor = '#008C46';
            btn.style.borderColor = '#008C46';
            btn.style.color = '#ffffff';
          }} catch (err) {{
            console.error(err);
            btn.innerText = 'Permita a área de transferência no navegador';
          }}

          setTimeout(function() {{
            btn.innerText = textoAntigo;
            btn.style.backgroundColor = '#ffffff';
            btn.style.borderColor = '#cbd5e1';
            btn.style.color = '#1e293b';
            btn.disabled = false;
          }}, 3000);
        }}, 'image/png');
      }} catch (e) {{
        console.error(e);
        btn.innerText = 'Erro ao gerar imagem';
        btn.disabled = false;
      }}
    }});
  </script>
</body>
</html>
"""

with area_botao:
    components.html(botoes_copiar_js, height=60)

with area_preview:
    st.markdown("<br>**Pré-visualização do Card**", unsafe_allow_html=True)
    components.html(card, height=600, scrolling=True)
    st.download_button("⬇️ Baixar como arquivo HTML", card, file_name=f"{nome_selecionado}.html", mime="text/html")