"""
Painel Dinâmico de Campanhas (Streamlit).

Rodar:  streamlit run app.py
"""
import html
import io
import json
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import ia_mecanica as ia
import metricas as m

PASTA_DADOS = Path(__file__).parent / "dados_exemplo"
TODAS = "__todas__"

st.set_page_config(layout="wide", page_title="Painel de Campanhas - Trade", page_icon="📊")


# =============================================================================
# Dados
# =============================================================================
@st.cache_data
def carregar_campanhas(pasta: str) -> dict:
    campanhas = {}
    for csv in sorted(Path(pasta).glob("*.csv")):
        mec = json.loads(csv.with_suffix(".json").read_text(encoding="utf-8"))
        df = pd.read_csv(csv, sep=";", dtype={"cod_vendedor": str})
        arte = csv.with_suffix(".png")
        campanhas[mec["campanha"]] = {"df": df, "mec": mec, "atualizado": csv.stat().st_mtime,
                                      "arte": arte.read_bytes() if arte.exists() else None}
    return campanhas


def pacote(nome: str, camp: dict, referencia: date) -> dict:
    """Tudo o que a página precisa de uma campanha, já calculado."""
    mec = camp["mec"]
    # Faixas confirmadas a partir da leitura da IA têm prioridade sobre as do arquivo
    confirmada = st.session_state.get(f"regra_ia_{nome}")
    faixas = [m.Faixa(**f) for f in (confirmada or mec["faixas"])]
    inicio, fim = date.fromisoformat(mec["inicio"]), date.fromisoformat(mec["fim"])
    du_total, du_dec = m.ritmo(inicio, fim, referencia)
    base = m.preparar(camp["df"], faixas)
    return {"nome": nome, "mec": mec, "faixas": faixas, "inicio": inicio, "fim": fim, "du_total": du_total,
            "du_dec": du_dec, "frac": du_dec / du_total if du_total else 1.0, "base": base,
            "cor": mec.get("cor", "#334155"), "unidade": mec.get("unidade", ""), "atualizado": camp["atualizado"],
            "arte": camp["arte"], "regra_origem": "ia" if confirmada else "arquivo"}


# =============================================================================
# Formatação
# =============================================================================
def fnum(v, casas=0):
    if v is None or pd.isna(v):
        return "—"
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fpct(v):
    return "—" if v is None or pd.isna(v) else fnum(v, 1) + "%"


def fmoeda(v):
    return "R$ " + fnum(v, 2)


def fq(v, unidade):
    return f"{fnum(v)} {unidade}".strip()


def etiqueta(txt, fundo="#eef2f7", cor="#334155", dica=""):
    t = f" title='{html.escape(dica, quote=True)}'" if dica else ""
    return (f"<span{t} style='display:inline-block;background:{fundo};color:{cor};padding:4px 10px;"
            f"border-radius:999px;font-size:12px;margin:6px 6px 0 0'>{html.escape(txt)}</span>")


def tabela_html(df: pd.DataFrame, cor: str, cor_texto: str) -> str:
    th = (f"background-color:{cor};color:{cor_texto};padding:10px;text-align:center;font-size:13px;"
          "position:sticky;top:0;z-index:1;")
    linhas = ['<table style="width:100%;border-collapse:collapse;font-family:Arial,sans-serif;"><thead><tr>']
    linhas += [f'<th style="{th}">{html.escape(str(c))}</th>' for c in df.columns]
    linhas.append("</tr></thead><tbody>")
    for i, (_, row) in enumerate(df.iterrows()):
        total = str(row.iloc[0]).upper() == "TOTAL"
        fundo = cor if total else ("#f8fafc" if i % 2 else "#ffffff")
        texto = cor_texto if total else "#1e293b"
        td = (f"padding:8px 10px;border-bottom:1px solid #e2e8f0;text-align:center;font-size:13px;"
              f"color:{texto};background-color:{fundo};font-weight:{'bold' if total else 'normal'};")
        linhas.append("<tr>" + "".join(f'<td style="{td}">{html.escape(str(v))}</td>' for v in row.values) + "</tr>")
    linhas.append("</tbody></table>")
    return "".join(linhas)


def tabela_resultados(df: pd.DataFrame, unidade: str) -> pd.DataFrame:
    """Linhas por vendedor + TOTAL, já formatadas para exibir."""
    validos = df[~df["vago"]]
    t = df.sort_values("atingimento_pct", ascending=False)
    linhas = [{
        "Vendedor": r["vendedor"], "Equipe": r["equipe"], "Meta": fq(r["meta"], unidade),
        "Realizado": fq(r["realizado"], unidade), "% Meta": fpct(r["atingimento_pct"]),
        "Falta p/ próxima faixa": "—" if pd.isna(r["falta_proxima_faixa"]) else fq(r["falta_proxima_faixa"], unidade),
        "Prêmio": fmoeda(r["premio"]),
    } for _, r in t.iterrows()]
    meta, real = validos["meta"].sum(), validos["realizado"].sum()
    linhas.append({"Vendedor": "TOTAL", "Equipe": "", "Meta": fq(meta, unidade), "Realizado": fq(real, unidade),
                   "% Meta": fpct(real / meta * 100 if meta else None), "Falta p/ próxima faixa": "",
                   "Prêmio": fmoeda(validos["premio"].sum())})
    return pd.DataFrame(linhas)


# =============================================================================
# Blocos visuais
# =============================================================================
def cartao_progresso(p: dict, df: pd.DataFrame, rotulo: str):
    r = m.resumo(df, p["du_total"], p["du_dec"])
    sit, cor, fundo = m.situacao(r["atingimento_pct"], p["frac"])
    larg = min(max(r["atingimento_pct"], 0), 100)
    pos = p["frac"] * 100
    marcador = ""
    if 0 < p["frac"] < 1 and r["atingimento_pct"] < 100:
        marcador = (f"<div title='Onde deveria estar hoje pelo calendário' style='position:absolute;left:{pos:.1f}%;"
                    f"top:-4px;bottom:-4px;width:2px;background:#64748b'></div>"
                    f"<div style='position:absolute;left:{pos:.1f}%;top:14px;transform:translateX(-50%);"
                    f"font-size:11px;color:#64748b;white-space:nowrap'>esperado hoje {fpct(pos)}</div>")

    def stat(rot, val):
        return (f"<div style='flex:1;min-width:120px'><div style='font-size:11px;color:#64748b;"
                f"text-transform:uppercase;letter-spacing:.04em'>{rot}</div>"
                f"<div style='font-size:16px;font-weight:600'>{val}</div></div>")

    du_rest = p["du_total"] - p["du_dec"]
    stats = stat("Faltam", fq(r["gap"], p["unidade"]))
    if du_rest > 0 and r["gap"] > 0:
        stats += stat(f"Por dia útil ({du_rest} restantes)", fq(r["gap"] / du_rest, p["unidade"]))
    stats += stat("Projeção no ritmo atual", fpct(r["projecao_pct"]))
    stats += stat("Prêmio acumulado", fmoeda(r["premio_total"]))

    st.markdown(f"""
<div style="border:1px solid rgba(100,116,139,.25);border-left:5px solid {cor};border-radius:10px;padding:14px 18px;margin:4px 0 14px 0">
  <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap">
    <div style="font-weight:700;font-size:15px">🎯 Meta da campanha
      <span style="font-weight:400;font-size:12px;color:#64748b">&nbsp;{html.escape(rotulo)}</span></div>
    <span style="background:{fundo};color:{cor};font-weight:600;font-size:12px;padding:3px 10px;border-radius:999px">{sit}</span>
  </div>
  <div style="display:flex;align-items:baseline;gap:10px;margin:10px 0 6px 0">
    <span style="font-size:30px;font-weight:700;color:{cor};line-height:1">{fpct(r['atingimento_pct'])}</span>
    <span style="font-size:14px;color:#64748b">{fq(r['realizado'], p['unidade'])} de {fq(r['meta'], p['unidade'])}</span>
  </div>
  <div style="position:relative;height:10px;background:rgba(100,116,139,.18);border-radius:999px;margin:6px 0 26px 0">
    <div style="width:{larg:.1f}%;height:100%;background:{cor};border-radius:999px"></div>{marcador}
  </div>
  <div style="display:flex;gap:16px;flex-wrap:wrap">{stats}</div>
</div>""", unsafe_allow_html=True)
    return r


def bloco_insights(p: dict, df: pd.DataFrame, r: dict):
    itens = m.insights(df, r, p["faixas"], p["du_total"], p["du_dec"], p["unidade"])
    lis = "".join(f"<li style='margin:4px 0'>{html.escape(i)}</li>" for i in itens)
    st.markdown(f"""
<div style="border-left:4px solid {p['cor']};background:rgba(100,116,139,.06);border-radius:0 8px 8px 0;padding:12px 18px;margin-bottom:10px">
  <div style="font-weight:700;margin-bottom:4px">💡 Insights <span style="font-weight:400;font-size:12px;color:#64748b">calculados a partir dos dados, sem IA</span></div>
  <ul style="margin:0;padding-left:18px;font-size:14px">{lis}</ul>
</div>""", unsafe_allow_html=True)
    for a in m.alertas(df):
        st.markdown(f"""<div style="padding:8px 12px;margin:4px 0;background:#fff4e5;border-left:3px solid #d97706;
border-radius:0 6px 6px 0;font-size:12.5px;color:#8a4b00">⚠️ {html.escape(a)}</div>""", unsafe_allow_html=True)


def card_email(p: dict, tabela: pd.DataFrame, cor: str, regras: str) -> str:
    cor_texto = m.contraste_texto(cor)
    bloco_regras = ""
    if regras.strip():
        bloco_regras = (f"<div style='padding:12px 16px;background:#f8fafc;border-bottom:1px solid #e2e8f0;"
                        f"font-size:13px;color:#334155'><strong>Regras da campanha</strong><br>"
                        f"{html.escape(regras).replace(chr(10), '<br>')}</div>")
    return f"""
<div style="border:2px solid {cor};border-radius:10px;overflow:hidden;font-family:Arial,sans-serif;background:#fff;max-width:1100px">
  <div style="background:{cor};color:{cor_texto};padding:15px;text-align:center">
    <h2 style="margin:0;font-size:20px">Atualização: {html.escape(p['nome'])}</h2>
    <p style="margin:5px 0 0 0;font-size:13px;opacity:.9">Acompanhamento de resultados · {datetime.now():%d/%m/%Y}</p>
  </div>{bloco_regras}
  <div style="overflow-x:auto">{tabela_html(tabela, cor, cor_texto)}</div>
</div>"""


def botoes_copiar(card: str, cor: str) -> str:
    cor_texto = m.contraste_texto(cor)
    return f"""
<html><head>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
 body{{margin:0;display:flex;gap:12px;align-items:center;height:100vh;font-family:sans-serif}}
 .b{{padding:10px 18px;border-radius:6px;cursor:pointer;font-size:14px;font-weight:bold;box-shadow:0 2px 5px rgba(0,0,0,.12)}}
 .h{{background:{cor};color:{cor_texto};border:2px solid {cor}}}
 .i{{background:#fff;color:#1e293b;border:2px solid #cbd5e1}}
</style></head><body>
<button id="bh" class="b h">📋 Copiar tabela (e-mail)</button>
<button id="bi" class="b i">🖼️ Copiar como imagem (WhatsApp)</button>
<div id="oculto" style="position:fixed;left:-9999px;top:0;width:1050px;background:#fff;padding:8px">{card}</div>
<script>
function aviso(btn, txt){{const a=btn.innerText;btn.innerText=txt;setTimeout(()=>btn.innerText=a,2500);}}
document.getElementById('bh').onclick=function(){{
  const r=document.createRange();r.selectNodeContents(document.getElementById('oculto'));
  const s=window.getSelection();s.removeAllRanges();s.addRange(r);
  try{{document.execCommand('copy');aviso(this,'Copiada! Cole no e-mail');}}catch(e){{aviso(this,'Não foi possível copiar');}}
  s.removeAllRanges();}};
document.getElementById('bi').onclick=async function(){{
  const btn=this;
  try{{const c=await html2canvas(document.querySelector('#oculto > div'),{{scale:2,backgroundColor:'#fff'}});
    c.toBlob(async b=>{{try{{await navigator.clipboard.write([new ClipboardItem({{'image/png':b}})]);aviso(btn,'Imagem copiada!');}}
    catch(e){{aviso(btn,'Permita a área de transferência');}}}});
  }}catch(e){{aviso(btn,'Erro ao gerar imagem');}}}};
</script></body></html>"""


# =============================================================================
# Página: todas as campanhas
# =============================================================================
def ir_para(nome):
    st.session_state["camp_sel"] = nome


def pagina_todas(pacotes: list[dict]):
    st.subheader("📊 Todas as campanhas")
    linhas = []
    for p in pacotes:
        b = p["base"]
        validos = b[(b["meta"] > 0) & (~b["vago"])]
        r = m.resumo(b, p["du_total"], p["du_dec"])
        sit, cor, fundo = m.situacao(r["atingimento_pct"], p["frac"])
        primeira = min(f.minimo_pct for f in p["faixas"])
        linhas.append({"p": p, "r": r, "sit": sit, "cor": cor, "fundo": fundo,
                       "proj": r["projecao_pct"] or 0,
                       "bateram": f"{int((validos['atingimento_pct'] >= primeira).sum())} de {len(validos)}"})

    grupos = [("todas", "Campanhas"), ("✅", "Batidas"), ("🟢", "No ritmo"), ("🟡", "Atenção"), ("🔴", "Fora do ritmo")]
    filtro = st.session_state.get("filtro_sit")
    with st.container(border=True):
        cols = st.columns(len(grupos))
        for col, (g, rot) in zip(cols, grupos):
            qtd = len(linhas) if g == "todas" else sum(1 for l in linhas if l["sit"].startswith(g))
            ativo = (filtro == g) or (g == "todas" and not filtro)
            if col.button(f"**{qtd}**  \n{rot}", key=f"sit_{g}", use_container_width=True,
                          type="primary" if ativo else "secondary", disabled=(qtd == 0 and g != "todas")):
                st.session_state["filtro_sit"] = None if g in ("todas", filtro) else g
                st.rerun()
    if filtro:
        linhas = [l for l in linhas if l["sit"].startswith(filtro)]

    p0 = pacotes[0]
    st.caption(f"{p0['du_dec']} de {p0['du_total']} dias úteis decorridos no mês · vendas até o dia anterior · dados fictícios")

    with st.container(border=True):
        st.markdown("**Panorama** · da mais atrasada para a mais adiantada · clique no nome para abrir a campanha")
        larg = [2.6, 2.0, 0.9, 1.1, 1.3, 1.0, 1.6]
        for c, t in zip(st.columns(larg), ["Campanha", "Realizado / Meta", "% meta", "Projeção",
                                           "Em faixa de prêmio", "Termina em", "Situação"]):
            c.markdown(f"<span style='font-size:12px;color:#64748b;font-weight:600'>{t}</span>", unsafe_allow_html=True)
        for l in sorted(linhas, key=lambda x: x["proj"]):
            p, r = l["p"], l["r"]
            cols = st.columns(larg, vertical_alignment="center")
            cols[0].button(p["nome"], key=f"ir_{p['nome']}", use_container_width=True, on_click=ir_para, args=(p["nome"],))
            cols[1].markdown(f"{fq(r['realizado'], p['unidade'])} / {fq(r['meta'], p['unidade'])}")
            cols[2].markdown(fpct(r["atingimento_pct"]))
            cols[3].markdown(fpct(r["projecao_pct"]))
            cols[4].markdown(l["bateram"])
            cols[5].markdown(f"{p['fim']:%d/%m}")
            cols[6].markdown(f"<span style='background:{l['fundo']};color:{l['cor']};font-weight:600;font-size:12px;"
                             f"padding:3px 10px;border-radius:999px'>{l['sit']}</span>", unsafe_allow_html=True)
        st.caption("Projeção = % atingido ÷ % dos dias úteis decorridos. Atenção: projeção entre 85% e 100%. "
                   "Fora do ritmo: abaixo de 85%.")

    st.markdown("**Destaques**")
    cols = st.columns(min(3, len(linhas)) or 1)
    for col, l in zip(cols, sorted(linhas, key=lambda x: x["proj"])[:3]):
        p = l["p"]
        g = m.por_grupo(p["base"], "gerencia")
        with col.container(border=True):
            st.markdown(f"<div style='border-left:4px solid {p['cor']};padding-left:10px'><b>{html.escape(p['nome'])}</b><br>"
                        f"<span style='font-size:13px;color:#64748b'>Mais distante da meta: {html.escape(g.iloc[-1]['gerencia'])} "
                        f"({fpct(g.iloc[-1]['atingimento_pct'])})</span></div>", unsafe_allow_html=True)


# =============================================================================
# Página: uma campanha
# =============================================================================
def bloco_mecanica(p: dict):
    """Arte da campanha + leitura das regras pela IA, que vira sugestão para a pessoa confirmar."""
    if not p["arte"]:
        st.info("Esta campanha não tem arte da mecânica.")
        return
    c_img, c_ia = st.columns([1.1, 1])
    c_img.image(p["arte"], use_container_width=True)
    with c_ia:
        st.markdown("**🤖 Leitura da mecânica pela IA**")
        st.caption("A IA lê a arte e sugere as faixas de premiação. Uma chamada por arte: depois fica em cache.")
        chave = f"leitura_{p['nome']}"
        em_cache = ia.ler_cache().get(ia.chave_cache(p["arte"]))
        if em_cache and chave not in st.session_state:
            st.session_state[chave] = {**em_cache, "origem": "cache"}
        if not ia.ia_disponivel() and chave not in st.session_state:
            st.info("Para ativar, defina a variável de ambiente GEMINI_API_KEY (a cota gratuita do Gemini basta) "
                    "e reinicie o painel.")
            return
        if st.button("Ler mecânica com IA" if chave not in st.session_state else "Ler de novo (ignora o cache)",
                     key=f"btn_{chave}", disabled=not ia.ia_disponivel()):
            try:
                with st.spinner("Lendo a arte..."):
                    st.session_state[chave] = ia.ler_mecanica(p["arte"], forcar=chave in st.session_state)
            except Exception as e:
                st.error(f"Não foi possível ler a mecânica: {e}")
        leitura = st.session_state.get(chave)
        if not leitura:
            return
        regras, uso = leitura["regras"], leitura.get("uso") or {}
        conf_cor = {"alta": ("#e7f6ec", "#17643a"), "media": ("#fff4e5", "#8a4b00")}.get(regras["confianca"],
                                                                                         ("#fdecee", "#7a1820"))
        st.markdown(etiqueta(f"Confiança {regras['confianca']}", *conf_cor)
                    + etiqueta("do cache, sem gastar tokens" if leitura.get("origem") == "cache" else "lida agora"),
                    unsafe_allow_html=True)
        st.markdown(f"_{html.escape(regras['resumo'])}_")
        for f in regras["faixas"]:
            st.markdown(f"- A partir de **{f['minimo_pct']:.0f}%** da meta: **{fmoeda(f['premio'])}**")
        if regras["criterios"]:
            st.caption("Critérios: " + "; ".join(regras["criterios"]))
        if uso.get("total"):
            st.caption(f"Tokens: {uso['entrada']} de entrada + {uso['saida']} de saída = {uso['total']} "
                       f"({uso['modelo']})")
        pode_usar = regras["base_faixas"] == "percentual_meta" and regras["faixas"]
        if st.button("✓ Usar estas faixas na campanha", key=f"usar_{chave}", type="primary", disabled=not pode_usar,
                     help="As faixas lidas passam a valer para prêmios, insights e fechamento."):
            st.session_state[f"regra_ia_{p['nome']}"] = regras["faixas"]
            st.rerun()


def pagina_campanha(p: dict):
    base = p["base"]

    # --- Filtros na barra lateral (em cascata)
    st.sidebar.divider()
    st.sidebar.header("Ver como e filtros")
    df = base
    ger = st.sidebar.multiselect("Gerência", sorted(df["gerencia"].unique()), placeholder="Todas")
    if ger:
        df = df[df["gerencia"].isin(ger)]
    eq = st.sidebar.multiselect("Equipe", sorted(df["equipe"].unique()), placeholder="Todas")
    if eq:
        df = df[df["equipe"].isin(eq)]
    vend = st.sidebar.multiselect("Vendedor", sorted(df.loc[~df["vago"], "vendedor"].unique()), placeholder="Todos")
    if vend:
        df = df[df["vendedor"].isin(vend)]
    if vend and len(vend) == 1:
        rotulo = f"Visão individual — {vend[0]}"
    elif eq and len(eq) == 1:
        rotulo = f"Visão da equipe {eq[0]}"
    elif ger and len(ger) == 1:
        rotulo = f"Visão da gerência {ger[0]}"
    else:
        rotulo = f"Visão Trade — compilado de {df['gerencia'].nunique()} gerências"

    # --- Cabeçalho
    r_total = m.resumo(base, p["du_total"], p["du_dec"])
    sit, cor_sit, fundo_sit = m.situacao(r_total["atingimento_pct"], p["frac"])
    with st.container(border=True):
        c_tit, c_mail, c_exp = st.columns([3.4, 1.4, 1.5], vertical_alignment="center")
        c_tit.markdown(f"<h2 style='margin:0;padding:0'>{html.escape(p['nome'])}</h2>", unsafe_allow_html=True)
        c_mail.button("📧 Disparar e-mails", use_container_width=True, disabled=True,
                      help="Na versão real, envia o resumo de cada gerência pelo Outlook. Desativado nesta demonstração.")
        fech = m.fechamento(base, p["nome"])
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as w:
            fech.to_excel(w, sheet_name="Fechamento", index=False)
            m.por_grupo(base, "gerencia").to_excel(w, sheet_name="Resumo por gerência", index=False)
        c_exp.download_button("📤 Fechamento (Excel)", buf.getvalue(), use_container_width=True,
                              file_name=f"fechamento_{p['nome'].replace(' ', '_')}.xlsx",
                              help=f"{len(fech)} vendedores com prêmio, total de {fmoeda(fech['premio'].sum())}.")
        regra_txt = " · ".join(f"{f.minimo_pct:.0f}% → {fmoeda(f.premio)}" for f in sorted(p["faixas"], key=lambda x: x.minimo_pct))
        st.markdown("<div>" + etiqueta(sit, fundo_sit, cor_sit, "Situação da campanha inteira pelo ritmo de dias úteis")
                    + etiqueta(f"Vigência {p['inicio']:%d/%m} a {p['fim']:%d/%m}",
                               dica=f"{p['du_dec']} de {p['du_total']} dias úteis decorridos")
                    + (etiqueta("Regra: lida pela IA ✓ confirmada", "#e7f6ec", "#17643a", regra_txt)
                       if p["regra_origem"] == "ia" else etiqueta("Regra: digitada no arquivo", dica=regra_txt))
                    + etiqueta(f"Planilha de {datetime.fromtimestamp(p['atualizado']):%d/%m, %H:%M}")
                    + "</div>", unsafe_allow_html=True)

    with st.expander("🖼️ Mecânica, regulamento e leitura da IA", expanded=False):
        bloco_mecanica(p)

    # --- Progresso, insights e alertas
    r = cartao_progresso(p, df, rotulo)
    bloco_insights(p, df, r)

    # --- Resultados
    st.subheader("Resultados")
    if df["gerencia"].nunique() > 1 or df["equipe"].nunique() > 1:
        nivel = "gerencia" if df["gerencia"].nunique() > 1 else "equipe"
        g = m.por_grupo(df, nivel).set_index(nivel)["atingimento_pct"]
        st.bar_chart(g, horizontal=True, color=p["cor"], y_label="% da meta", height=220)
    tabela = tabela_resultados(df, p["unidade"])
    st.markdown(f"<div style='max-height:520px;overflow:auto;border-radius:8px;border:1px solid #e2e8f0'>"
                f"{tabela_html(tabela, p['cor'], m.contraste_texto(p['cor']))}</div>", unsafe_allow_html=True)

    # --- Card para e-mail / WhatsApp
    st.header("Card formatado para e-mail / WhatsApp")
    c_a, c_b = st.columns([1, 3])
    cor = c_a.color_picker("Cor principal da marca", p["cor"])
    regras = c_b.text_area("Regras da campanha (opcional)", placeholder="Ex.: Bateu a meta, levou o prêmio!",
                           value="\n".join(f"A partir de {f.minimo_pct:.0f}% da meta: {fmoeda(f.premio)}"
                                           for f in sorted(p["faixas"], key=lambda x: x.minimo_pct)))
    card = card_email(p, tabela, cor, regras)
    components.html(botoes_copiar(card, cor), height=60)
    st.markdown("**Pré-visualização do card**")
    components.html(card, height=520, scrolling=True)


# =============================================================================
# Execução
# =============================================================================
campanhas = carregar_campanhas(str(PASTA_DADOS))
if not campanhas:
    st.error("Nenhuma campanha encontrada. Rode antes: python gerar_dados_exemplo.py")
    st.stop()

st.title("Painel Dinâmico de Campanhas")
st.sidebar.header("Campanha & Dados")
opcoes = [TODAS] + list(campanhas)
if st.session_state.get("camp_sel") not in opcoes:
    st.session_state["camp_sel"] = TODAS
escolha = st.sidebar.selectbox("Selecione a campanha:", opcoes, key="camp_sel",
                               format_func=lambda n: "📊 Todas as campanhas" if n == TODAS else n)
referencia = st.sidebar.date_input("Data de referência", value=date.today(), format="DD/MM/YYYY")
st.sidebar.caption("Dados fictícios, gerados por gerar_dados_exemplo.py")

pacotes = [pacote(n, c, referencia) for n, c in campanhas.items()]
if escolha == TODAS:
    pagina_todas(pacotes)
else:
    pagina_campanha(next(p for p in pacotes if p["nome"] == escolha))
